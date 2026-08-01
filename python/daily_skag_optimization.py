"""
Daily SKAG Optimization - No Ad Spend Pass
Reads config from SKAG_Optimization_Config.xlsx (dropdowns).
Runs daily via Task Scheduler or manually via .bat file.
"""
import json, requests, time, sys, os, logging
from datetime import datetime, timedelta
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')

# --- Auth (fixed per LWA app) ---
CID = os.environ["AMZN_ADS_CLIENT_ID"]
CS  = os.environ["AMZN_ADS_CLIENT_SECRET"]
RT  = os.environ["AMZN_ADS_REFRESH_TOKEN"]
API = "https://advertising-api.amazon.com"

# --- Read config from Excel ---
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(SCRIPT_DIR, "SKAG_Optimization_Config.xlsx")

def load_config():
    wb = openpyxl.load_workbook(CONFIG_PATH, data_only=True)
    ws = wb.active
    cfg = {}
    for row in ws.iter_rows(min_row=2, max_col=2, values_only=False):
        key = row[0].value
        val = row[1].value
        if key:
            cfg[key.strip()] = val
    wb.close()
    return cfg

cfg = load_config()

PID = str(cfg.get("Profile ID", ""))
ASIN = str(cfg.get("ASIN", ""))
PREFIX = str(cfg.get("Campaign Name Prefix", "ACCT"))
NO_SPEND_ENABLED = str(cfg.get("Enabled", "TRUE")).upper() == "TRUE"
LOOKBACK_DAYS = int(cfg.get("Lookback Days", 14))
BID_OFFSET = float(cfg.get("Bid Offset", 0.05))
CPC_CAP_RAW = str(cfg.get("CPC Cap", "NONE")).strip().upper()
CPC_CAP = None if CPC_CAP_RAW == "NONE" else float(CPC_CAP_RAW)

LOG_DIR = os.path.join(SCRIPT_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(LOG_DIR, f"skag_opt_{datetime.now():%Y%m%d_%H%M%S}.log")),
        logging.StreamHandler(),
    ]
)
log = logging.getLogger(__name__)


def refresh_token():
    resp = requests.post("https://api.amazon.com/auth/o2/token", data={
        "grant_type": "refresh_token",
        "refresh_token": RT,
        "client_id": CID,
        "client_secret": CS,
    })
    resp.raise_for_status()
    token = resp.json()["access_token"]
    log.info("Token refreshed")
    return token


def headers_for(token, content_type):
    return {
        "Authorization": f"Bearer {token}",
        "Amazon-Advertising-API-ClientId": CID,
        "Amazon-Advertising-API-Scope": PID,
        "Content-Type": content_type,
        "Accept": content_type,
    }


# --- Step 1: List all SKAG campaigns ---
def list_skag_campaigns(token):
    url = f"{API}/sp/campaigns/list"
    ct = "application/vnd.spCampaign.v3+json"
    h = headers_for(token, ct)

    all_camps = []
    next_token = None

    while True:
        body = {
            "stateFilter": {"include": ["ENABLED"]},
            "maxResults": 100,
        }
        if next_token:
            body["nextToken"] = next_token

        resp = requests.post(url, headers=h, json=body)
        resp.raise_for_status()
        data = resp.json()

        for c in data.get("campaigns", []):
            if "SKAG" in c.get("name", ""):
                all_camps.append(c)

        next_token = data.get("nextToken")
        if not next_token:
            break
        time.sleep(0.3)

    log.info(f"Found {len(all_camps)} SKAG campaigns")
    return all_camps


# --- Step 2: Get spend data via async report ---
def request_campaign_report(token):
    today = datetime.now()
    start = (today - timedelta(days=LOOKBACK_DAYS)).strftime("%Y-%m-%d")
    end = today.strftime("%Y-%m-%d")

    url = f"{API}/reporting/reports"
    ct = "application/vnd.createasyncreportrequest.v3+json"
    h = headers_for(token, ct)

    body = {
        "name": "SKAG spend report",
        "startDate": start,
        "endDate": end,
        "configuration": {
            "adProduct": "SPONSORED_PRODUCTS",
            "groupBy": ["campaign"],
            "columns": ["campaignId", "campaignName", "cost", "impressions", "clicks"],
            "reportTypeId": "spCampaigns",
            "timeUnit": "SUMMARY",
            "format": "GZIP_JSON",
        }
    }

    for attempt in range(5):
        resp = requests.post(url, headers=h, json=body)
        if resp.status_code in (425, 429):
            wait = 60 * (attempt + 1)
            log.info(f"Report request throttled ({resp.status_code}), retrying in {wait}s...")
            time.sleep(wait)
            continue
        resp.raise_for_status()
        report_id = resp.json()["reportId"]
        log.info(f"Report requested: {report_id}")
        return report_id

    raise Exception("Failed to request report after 5 attempts")


def poll_report(token, report_id, max_wait=600):
    url = f"{API}/reporting/reports/{report_id}"
    h = headers_for(token, "application/vnd.createasyncreportrequest.v3+json")

    start = time.time()
    wait = 30
    while time.time() - start < max_wait:
        time.sleep(wait)
        resp = requests.get(url, headers=h)
        if resp.status_code == 429:
            log.info("Rate limited, backing off 60s...")
            time.sleep(60)
            continue

        resp.raise_for_status()
        data = resp.json()
        status = data.get("status")

        if status == "COMPLETED":
            dl_url = data.get("url")
            log.info("Report ready, downloading...")
            return dl_url
        elif status == "FAILED":
            log.error(f"Report failed: {data}")
            return None

        log.info(f"Report status: {status}, waiting {wait}s...")
        wait = min(wait + 15, 60)

    log.error("Report timed out")
    return None


def download_report(url):
    import gzip
    resp = requests.get(url)
    resp.raise_for_status()
    raw = gzip.decompress(resp.content)
    return json.loads(raw)


# --- Step 3: Get keywords for each campaign ---
def list_keywords_for_campaigns(token, campaign_ids):
    url = f"{API}/sp/keywords/list"
    ct = "application/vnd.spKeyword.v3+json"
    h = headers_for(token, ct)

    all_kws = []

    # Batch campaign IDs in chunks (API may have limits)
    for i in range(0, len(campaign_ids), 50):
        chunk = campaign_ids[i:i+50]
        body = {
            "campaignIdFilter": {"include": chunk},
            "stateFilter": {"include": ["ENABLED"]},
            "maxResults": 1000,
        }
        resp = requests.post(url, headers=h, json=body)
        resp.raise_for_status()
        data = resp.json()
        all_kws.extend(data.get("keywords", []))
        time.sleep(0.3)

    log.info(f"Found {len(all_kws)} keywords across {len(campaign_ids)} campaigns")
    return all_kws


# --- Step 4: Get bid recommendations ---
def get_bid_recommendation(token, campaign_id, ad_group_id, keyword_text):
    url = f"{API}/sp/targets/bid/recommendations"
    ct = "application/vnd.spThemeBasedBidRecommendation.v3+json"
    h = headers_for(token, ct)

    body = {
        "recommendationType": "BIDS_FOR_EXISTING_AD_GROUP",
        "adGroupId": ad_group_id,
        "campaignId": campaign_id,
        "targetingExpressions": [{"type": "KEYWORD_EXACT_MATCH", "value": keyword_text}]
    }

    resp = requests.post(url, headers=h, json=body)
    if resp.status_code != 200:
        log.warning(f"Bid rec failed for '{keyword_text}': {resp.status_code}")
        return None

    data = resp.json()
    recs = data.get("bidRecommendations", [])
    if not recs:
        log.warning(f"No bid recs for '{keyword_text}'")
        return None

    targets = recs[0].get("bidRecommendationsForTargetingExpressions", [])
    if not targets or not targets[0].get("bidValues"):
        log.warning(f"No bid values for '{keyword_text}'")
        return None

    bids = targets[0]["bidValues"]
    # Order is: [low, suggested, high] - each has just "suggestedBid"
    if len(bids) < 3:
        log.warning(f"Incomplete bid recs for '{keyword_text}': {bids}")
        return None

    low = bids[0].get("suggestedBid")
    suggested = bids[1].get("suggestedBid")
    high = bids[2].get("suggestedBid")

    return {"low": low, "suggested": suggested, "high": high}


# --- Step 5: Compute optimization ---
def compute_optimization(keyword_text, current_bid, bid_rec, campaign_id, ad_group_id, keyword_id):
    low = bid_rec["low"]
    high = bid_rec["high"]

    new_bid = round(low + BID_OFFSET, 2)

    # Apply CPC cap if set
    if CPC_CAP is not None and new_bid > CPC_CAP:
        new_bid = CPC_CAP

    tos_mult = round(((high / new_bid) - 1) * 100) if new_bid > 0 else 0

    today = datetime.now().strftime("%Y%m%d")
    new_name = f"{PREFIX} | {ASIN} | SKAG | {keyword_text} | E | ${new_bid:.2f} - {tos_mult}% - ${high:.2f} | {today}"

    return {
        "campaignId": campaign_id,
        "adGroupId": ad_group_id,
        "keywordId": keyword_id,
        "keywordText": keyword_text,
        "currentBid": current_bid,
        "newBid": new_bid,
        "tosMultiplier": tos_mult,
        "highBid": high,
        "newName": new_name,
    }


# --- Step 6: Apply updates ---
def apply_keyword_bids(token, optimizations):
    url = f"{API}/sp/keywords"
    ct = "application/vnd.spKeyword.v3+json"
    h = headers_for(token, ct)

    payloads = [{"keywordId": o["keywordId"], "bid": o["newBid"]} for o in optimizations]
    resp = requests.put(url, headers=h, json={"keywords": payloads})

    if resp.status_code in (200, 207):
        data = resp.json()
        success = len(data.get("keywords", {}).get("success", []))
        errors = data.get("keywords", {}).get("error", [])
        log.info(f"Keyword bids: {success} updated, {len(errors)} errors")
        for e in errors[:5]:
            log.error(f"  Keyword error: {e}")
        return success
    else:
        log.error(f"Keyword update failed: {resp.status_code} {resp.text[:300]}")
        return 0


def apply_campaign_updates(token, optimizations):
    url = f"{API}/sp/campaigns"
    ct = "application/vnd.spCampaign.v3+json"
    h = headers_for(token, ct)

    payloads = [{
        "campaignId": o["campaignId"],
        "name": o["newName"],
        "dynamicBidding": {
            "placementBidding": [{"placement": "PLACEMENT_TOP", "percentage": o["tosMultiplier"]}],
            "strategy": "LEGACY_FOR_SALES",
        }
    } for o in optimizations]

    resp = requests.put(url, headers=h, json={"campaigns": payloads})

    if resp.status_code in (200, 207):
        data = resp.json()
        success = len(data.get("campaigns", {}).get("success", []))
        errors = data.get("campaigns", {}).get("error", [])
        log.info(f"Campaigns: {success} updated, {len(errors)} errors")
        for e in errors[:5]:
            log.error(f"  Campaign error: {e}")
        return success
    else:
        log.error(f"Campaign update failed: {resp.status_code} {resp.text[:300]}")
        return 0


# --- Main ---
def main():
    log.info("=" * 60)
    log.info("SKAG No-Ad-Spend Optimization - Starting")
    log.info("=" * 60)
    log.info(f"Config: Profile={PID}, ASIN={ASIN}, Prefix={PREFIX}")
    log.info(f"Config: Lookback={LOOKBACK_DAYS}d, Offset=${BID_OFFSET}, Cap={CPC_CAP or 'NONE'}")

    if not NO_SPEND_ENABLED:
        log.info("No-Spend pass is DISABLED in config. Exiting.")
        return

    # Auth
    token = refresh_token()

    # 1. List all SKAG campaigns
    skag_camps = list_skag_campaigns(token)
    if not skag_camps:
        log.info("No SKAG campaigns found. Exiting.")
        return

    camp_id_to_info = {}
    for c in skag_camps:
        camp_id_to_info[c["campaignId"]] = {
            "name": c["name"],
            "placementBidding": c.get("dynamicBidding", {}).get("placementBidding", []),
        }

    # 2. Get spend data
    report_id = request_campaign_report(token)
    dl_url = poll_report(token, report_id)
    if not dl_url:
        log.error("Could not get spend report. Exiting.")
        return

    report_rows = download_report(dl_url)

    # Map campaign spend
    spend_map = {}
    for row in report_rows:
        cid = str(row.get("campaignId", ""))
        cost = float(row.get("cost", 0))
        spend_map[cid] = cost

    # 3. Filter to zero-spend SKAG campaigns
    zero_spend_ids = []
    for cid in camp_id_to_info:
        if spend_map.get(cid, 0) == 0:
            zero_spend_ids.append(cid)

    log.info(f"Zero-spend SKAGs: {len(zero_spend_ids)} / {len(skag_camps)}")

    if not zero_spend_ids:
        log.info("All SKAGs have spend. No-ad-spend pass complete (nothing to do).")
        return

    # 4. Get keywords for zero-spend campaigns
    keywords = list_keywords_for_campaigns(token, zero_spend_ids)

    # Build keyword lookup: campaign_id -> keyword info
    kw_by_camp = {}
    for kw in keywords:
        cid = kw["campaignId"]
        if cid not in kw_by_camp:
            kw_by_camp[cid] = []
        kw_by_camp[cid].append(kw)

    # 5. Get bid recommendations and compute optimizations
    optimizations = []
    skipped = []

    for cid in zero_spend_ids:
        kws = kw_by_camp.get(cid, [])
        if not kws:
            log.warning(f"No keywords for campaign {cid} ({camp_id_to_info[cid]['name']})")
            continue

        # SKAG = 1 keyword per campaign, take the first enabled one
        kw = kws[0]
        keyword_text = kw["keywordText"]
        keyword_id = kw["keywordId"]
        ad_group_id = kw["adGroupId"]
        current_bid = kw.get("bid", 0)

        log.info(f"Getting bid rec: {keyword_text}")
        bid_rec = get_bid_recommendation(token, cid, ad_group_id, keyword_text)
        time.sleep(0.5)  # rate limit

        if not bid_rec or bid_rec["low"] is None or bid_rec["high"] is None:
            skipped.append(keyword_text)
            continue

        opt = compute_optimization(keyword_text, current_bid, bid_rec, cid, ad_group_id, keyword_id)
        optimizations.append(opt)
        log.info(f"  {keyword_text}: ${current_bid:.2f} -> ${opt['newBid']:.2f}, TOS {opt['tosMultiplier']}%")

    if skipped:
        log.warning(f"Skipped {len(skipped)} keywords (no bid recs): {skipped}")

    if not optimizations:
        log.info("No optimizations to apply.")
        return

    log.info(f"\nApplying {len(optimizations)} optimizations...")

    # 6. Apply
    # Refresh token in case it expired during bid rec pulls
    token = refresh_token()

    kw_success = apply_keyword_bids(token, optimizations)
    time.sleep(1)
    camp_success = apply_campaign_updates(token, optimizations)

    # Save results
    results_file = os.path.join(LOG_DIR, f"skag_opt_results_{datetime.now():%Y%m%d}.json")
    with open(results_file, "w") as f:
        json.dump({
            "timestamp": datetime.now().isoformat(),
            "total_skags": len(skag_camps),
            "zero_spend": len(zero_spend_ids),
            "optimized": len(optimizations),
            "skipped": skipped,
            "keyword_updates": kw_success,
            "campaign_updates": camp_success,
            "details": optimizations,
        }, f, indent=2)

    log.info(f"Results saved to {results_file}")
    log.info("=" * 60)
    log.info(f"DONE: {kw_success} keywords, {camp_success} campaigns updated")
    log.info("=" * 60)


if __name__ == "__main__":
    main()
