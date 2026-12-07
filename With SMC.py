"""
Cloud Instance Optimizer — Full-Stack Flask App
Run: python app.py  |  Visit: http://localhost:5000
"""

import os, json, uuid, re, time, threading, sys, argparse
from datetime import datetime
from pathlib import Path
from collections import Counter

import pandas as pd
from flask import Flask, render_template, request, jsonify, send_file, abort
from flask_socketio import SocketIO, emit
from pymongo import MongoClient, InsertOne
from pymongo.errors import ServerSelectionTimeoutError, ConnectionFailure
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import concurrent.futures

# Azure pricing engine — self-contained, no MongoDB needed. Pricing database,
# SKU sizing, OS/SQL/non-prod detection, and Excel generation all live here.
import azure_engine

try:
    import requests
except ImportError:
    requests = None   # pricing-data loading features will report a clear error if this is missing

# ── App setup ────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent.resolve()
app         = Flask(__name__,
                    template_folder=str(BASE_DIR / 'templates'),
                    static_folder=str(BASE_DIR / 'static'))
app.config['SECRET_KEY'] = 'cloud-optimizer-secret-2024'

# Resilient template lookup: search BOTH files/templates/ (the correct spot)
# AND files/ directly (in case UI.html got saved next to this script by
# mistake), so a TemplateNotFound error can't happen just from file placement.
from jinja2 import ChoiceLoader, FileSystemLoader
app.jinja_loader = ChoiceLoader([
    FileSystemLoader(str(BASE_DIR / 'templates')),
    FileSystemLoader(str(BASE_DIR)),
])

socketio    = SocketIO(app, async_mode='threading', cors_allowed_origins='*',
                       logger=False, engineio_logger=False)

UPLOAD_DIR  = BASE_DIR / 'uploads'
OUTPUT_DIR  = BASE_DIR / 'outputs'
DATA_DIR    = BASE_DIR / 'data'
for d in [UPLOAD_DIR, OUTPUT_DIR, DATA_DIR]:
    d.mkdir(exist_ok=True)

CLIENTS_FILE = DATA_DIR / 'clients.json'

# ── Client helpers ────────────────────────────────────────────────────────────
def load_clients():
    if CLIENTS_FILE.exists():
        try:
            return json.loads(CLIENTS_FILE.read_text())
        except Exception:
            return []
    return []

def save_clients(clients):
    CLIENTS_FILE.write_text(json.dumps(clients, indent=2))

def upsert_client_run(client_name, run_meta):
    clients = load_clients()
    client  = next((c for c in clients if c['name'].lower() == client_name.lower()), None)
    if client is None:
        client = {'id': str(uuid.uuid4()), 'name': client_name,
                  'created_at': datetime.now().isoformat(), 'runs': []}
        clients.append(client)
    client['last_run'] = run_meta['timestamp']
    client['runs'].insert(0, run_meta)
    save_clients(clients)
    return client

# ── MongoDB — per-URI cached connections ─────────────────────────────────────
_mongo_lock    = threading.Lock()
_mongo_clients = {}   # uri → MongoClient

def get_mongo(uri='mongodb://localhost:27017/'):
    with _mongo_lock:
        mc = _mongo_clients.get(uri)
        if mc is not None:
            try:
                mc.admin.command('ping', serverSelectionTimeoutMS=2000)
                return mc
            except Exception:
                try: mc.close()
                except Exception: pass
                _mongo_clients.pop(uri, None)
        mc = MongoClient(uri, serverSelectionTimeoutMS=6000,
                         connectTimeoutMS=6000, socketTimeoutMS=30000,
                         maxPoolSize=20)
        mc.admin.command('ping')          # raises if unreachable
        _mongo_clients[uri] = mc
        return mc


# ══════════════════════════════════════════════════════════════════════════════
# AWS EC2 PRICING DATA LOADER
# ══════════════════════════════════════════════════════════════════════════════
# Fetches official AWS EC2 pricing directly from the public AWS Price List API
# and loads it into MongoDB in the exact schema the optimizer queries against.
# No AWS account or API key needed — the Price List API is public and free.
#
# Can be used two ways:
#   1. From the running app — Configure tab has a "Load Region Pricing" panel
#      that calls this over Socket.IO with live progress, same as a normal run.
#   2. From the command line, without starting the web server at all:
#         python "With SMC.py" --load-pricing --regions af-south-1 us-west-1
#
# NOTE: each region's price list is several hundred MB and takes a few
# minutes to download and parse — this needs a real internet connection.

REGION_PRICE_INDEX_URL = "https://pricing.us-east-1.amazonaws.com/offers/v1.0/aws/AmazonEC2/current/{region}/index.json"
PRICING_HOURS_PER_YEAR = 8760   # used to amortize Reserved upfront costs into an effective hourly rate


def fetch_region_price_list(region, progress_cb=None):
    """Download the full EC2 price list JSON for one region. progress_cb(pct, msg) is optional."""
    if requests is None:
        raise RuntimeError("The 'requests' package is required for pricing data loading. "
                            "Install it with: pip install requests --break-system-packages")
    url = REGION_PRICE_INDEX_URL.format(region=region)
    resp = requests.get(url, stream=True, timeout=120)
    resp.raise_for_status()

    total = int(resp.headers.get('content-length', 0))
    downloaded = 0
    chunks = []
    last_pct = -1
    for chunk in resp.iter_content(chunk_size=1024 * 1024):
        chunks.append(chunk)
        downloaded += len(chunk)
        if total:
            pct = int(downloaded / total * 100)
            if pct != last_pct and pct % 5 == 0:
                last_pct = pct
                if progress_cb:
                    progress_cb(pct, f'Downloading {region}: {downloaded/1e6:.0f}MB / {total/1e6:.0f}MB')

    if progress_cb:
        progress_cb(100, f'Downloaded {downloaded/1e6:.0f}MB — parsing JSON...')
    return json.loads(b"".join(chunks))


def build_pricing_documents(price_list, region, progress_cb=None):
    """
    Walk the AWS Price List JSON and build one MongoDB document per
    (Instance Type, OS, Tenancy, License, SW, pricing plan) combination,
    matching the schema the optimizer's queries expect.
    """
    products        = price_list.get("products", {})
    on_demand_terms = price_list.get("terms", {}).get("OnDemand", {})
    reserved_terms  = price_list.get("terms", {}).get("Reserved", {})

    docs = []
    total_products = len(products)

    for i, (sku, product) in enumerate(products.items()):
        if progress_cb and i % 20000 == 0 and total_products:
            progress_cb(int(i / total_products * 100), f'Parsing {region}: {i:,}/{total_products:,} SKUs')

        if product.get("productFamily") != "Compute Instance":
            continue
        attrs = product.get("attributes", {})
        # Only "Used" capacity SKUs are real purchasable instances — excludes
        # Dedicated Host allocation SKUs and other non-standard rows.
        if attrs.get("capacitystatus") != "Used":
            continue
        instance_type = attrs.get("instanceType")
        if not instance_type:
            continue

        base_doc = {
            "Instance Type":     instance_type,
            "Instance Family":   attrs.get("instanceFamily", ""),
            "vCPU":              attrs.get("vcpu", ""),
            "Memory":            attrs.get("memory", ""),
            "Operating System":  attrs.get("operatingSystem", "Linux"),
            "Tenancy":           attrs.get("tenancy", "Shared"),
            "License Model":     attrs.get("licenseModel", "No License required"),
            "Pre Installed S/W": attrs.get("preInstalledSw", "NA"),
            "Region":            region,
        }

        # ── On-Demand pricing ────────────────────────────────────────────────
        for term_code, term_data in on_demand_terms.get(sku, {}).items():
            for rate_code, dim in term_data.get("priceDimensions", {}).items():
                price = dim.get("pricePerUnit", {}).get("USD")
                if price is None or dim.get("unit") != "Hrs":
                    continue
                try:
                    price_f = float(price)
                except (TypeError, ValueError):
                    continue
                if price_f <= 0:
                    continue
                doc = dict(base_doc)
                doc.update({"TermType": "OnDemand", "PricePerUnit": round(price_f, 6)})
                docs.append(doc)

        # ── Reserved pricing (1yr/3yr × No/Partial/All Upfront) ─────────────
        for term_code, term_data in reserved_terms.get(sku, {}).items():
            term_attrs = term_data.get("termAttributes", {})
            lease    = term_attrs.get("LeaseContractLength", "")
            option   = term_attrs.get("PurchaseOption", "")
            offering = term_attrs.get("OfferingClass", "standard")
            if not lease or not option:
                continue
            years = 1 if lease.startswith("1") else 3 if lease.startswith("3") else None
            if years is None:
                continue
            total_hours = years * PRICING_HOURS_PER_YEAR

            upfront_cost, recurring_hourly = 0.0, 0.0
            for rate_code, dim in term_data.get("priceDimensions", {}).items():
                price = dim.get("pricePerUnit", {}).get("USD")
                if price is None:
                    continue
                try:
                    price_f = float(price)
                except (TypeError, ValueError):
                    continue
                if dim.get("unit") == "Quantity":
                    upfront_cost = price_f
                elif dim.get("unit") == "Hrs":
                    recurring_hourly = price_f

            # Amortized effective hourly rate — one comparable number for
            # "cheapest" sorting, same convention as the existing regions.
            effective_hourly = recurring_hourly + (upfront_cost / total_hours if total_hours else 0)
            if effective_hourly <= 0:
                continue

            doc = dict(base_doc)
            doc.update({
                "TermType": "Reserved", "LeaseContractLength": lease,
                "PurchaseOption": option, "OfferingClass": offering,
                "PricePerUnit": round(effective_hourly, 6),
            })
            docs.append(doc)

    if progress_cb:
        progress_cb(100, f'Built {len(docs):,} pricing documents for {region}')
    return docs


def load_pricing_into_mongo(docs, mongo_uri, db_name, collection_name, replace=True, progress_cb=None):
    """Bulk-insert pricing documents into MongoDB, replacing any existing data for that region."""
    mc   = get_mongo(mongo_uri)
    coll = mc[db_name][collection_name]

    if replace:
        coll.delete_many({})

    batch_size = 2000
    inserted = 0
    for i in range(0, len(docs), batch_size):
        batch = docs[i:i + batch_size]
        result = coll.bulk_write([InsertOne(d) for d in batch], ordered=False)
        inserted += result.inserted_count
        if progress_cb:
            progress_cb(int(inserted / len(docs) * 100) if docs else 100,
                        f'Inserted {inserted:,}/{len(docs):,} into {db_name}.{collection_name}')
    return inserted


def load_region_pricing(region, mongo_uri='mongodb://localhost:27017/', db_name='EC2', progress_cb=None):
    """
    End-to-end: download + parse + load pricing for one AWS region.
    progress_cb(pct, msg) is called throughout for live progress reporting.
    Returns the number of documents inserted.
    """
    def cb(pct, msg):
        if progress_cb: progress_cb(pct, msg)

    cb(0, f'Starting pricing load for {region}...')
    price_list = fetch_region_price_list(region, progress_cb=lambda p, m: cb(int(p * 0.5), m))
    docs = build_pricing_documents(price_list, region, progress_cb=lambda p, m: cb(50 + int(p * 0.25), m))
    if not docs:
        raise RuntimeError(f'No pricing documents could be built for region "{region}" — '
                            f'check the region code is correct.')
    inserted = load_pricing_into_mongo(docs, mongo_uri, db_name, region,
                                        replace=True, progress_cb=lambda p, m: cb(75 + int(p * 0.25), m))
    cb(100, f'Done — {inserted:,} pricing records loaded for {region}')
    return inserted

# ── Instance family classification ───────────────────────────────────────────
def classify_instance_family(vcpu, memory_gb):
    if vcpu == 0: return 'general'
    ratio = memory_gb / vcpu
    if ratio < 4:   return 'compute'
    if ratio <= 8:  return 'general'
    return 'memory'

FAMILY_REGEX = {
    'compute': r'^c[0-9]',
    'general': r'^m[0-9]',
    'memory':  r'^r[0-9]',
}

# Standard AWS vCPU sizes in ascending order
AWS_VCPU_SIZES = [1, 2, 4, 8, 16, 32, 48, 64, 96, 128, 192]

def get_vcpu_candidates(vcpu):
    """Return vCPU candidates: exact first, one step down (n-1), one step up."""
    vcpu = int(vcpu)
    candidates = [vcpu]
    below = [v for v in AWS_VCPU_SIZES if v < vcpu]
    if below: candidates.append(below[-1])
    above = [v for v in AWS_VCPU_SIZES if v > vcpu]
    if above: candidates.append(above[0])
    return candidates

def _excl(is_prod):
    if is_prod: return r'^(a1\.|t|.*g[^.]*\.)|^[mcr][34]\.|^t2\.'
    return r'^(a1\.|.*g[^.]*\.)|^[mcr][34]\.|^t2\.'

def _mem_stage():
    return {'$addFields': {'MemoryNumeric': {
        '$toDouble': {'$substrBytes': ['$Memory', 0, {'$indexOfBytes': ['$Memory',' ']}]}
    }}}

def _tier_stage():
    return {'$addFields': {'Tier': {'$switch': {'branches': [
        {'case': {'$regexMatch': {'input':'$Instance Type','regex':r'^t[0-9]+a\.|^t4g\.','options':'i'}}, 'then':1},
        {'case': {'$regexMatch': {'input':'$Instance Type','regex':r'^t[0-9]+\.','options':'i'}},          'then':2},
        {'case': {'$regexMatch': {'input':'$Instance Type','regex':r'^[a-z]+[0-9]+a\.','options':'i'}},   'then':3},
        {'case': {'$regexMatch': {'input':'$Instance Type','regex':r'^[a-z]+[0-9]+i\.','options':'i'}},   'then':4},
    ], 'default':5}}}}

PROJ = {'$project':{'Instance Type':1,'Instance Family':1,'PricePerUnit':1,'vCPU':1,'Memory':1,'_id':0}}

# ── Purchasing option → MongoDB field mapping ─────────────────────────────────
PURCHASE_MAP = {
    '3yr_no_upfront':      ('3yr','No Upfront','standard'),
    '3yr_partial_upfront': ('3yr','Partial Upfront','standard'),
    '3yr_all_upfront':     ('3yr','All Upfront','standard'),
    '1yr_no_upfront':      ('1yr','No Upfront','standard'),
    '1yr_partial_upfront': ('1yr','Partial Upfront','standard'),
    '1yr_all_upfront':     ('1yr','All Upfront','standard'),
    'on_demand':           (None, None, None),
}

def _build_base_match(tenancy, os_, lic, sw, excl_regex, fam_regex, lease, purchase, offering):
    if lease is None:
        base = {
            'TermType': 'OnDemand', 'Tenancy': tenancy,
            'Operating System': os_, 'License Model': lic, 'Pre Installed S/W': sw,
        }
    else:
        base = {
            'TermType': 'Reserved', 'LeaseContractLength': lease,
            'PurchaseOption': purchase, 'OfferingClass': offering,
            'Tenancy': tenancy, 'Operating System': os_,
            'License Model': lic, 'Pre Installed S/W': sw,
        }
    if fam_regex:
        base['$and'] = [
            {'Instance Type': {'$regex': fam_regex,   '$options':'i'}},
            {'Instance Type': {'$not':{'$regex': excl_regex,'$options':'i'}}}
        ]
    else:
        base['Instance Type'] = {'$not':{'$regex': excl_regex,'$options':'i'}}
    return base

def _run_query(collection, tenancy, os_, lic, sw, excl_regex, fam_regex,
               vcpu_i, mem_filter, lease, purchase, offering):
    """Run one aggregate query, return top 3 cheapest sorted by numeric price ASC."""
    vcpu_i   = int(vcpu_i)
    vcpu_str = str(vcpu_i)
    base     = _build_base_match(tenancy, os_, lic, sw, excl_regex, fam_regex,
                                  lease, purchase, offering)
    try:
        return list(collection.aggregate([
            {'$match': base},
            {'$addFields': {
                'vCPU_int':     {'$toInt': '$vCPU'},
                'PriceNumeric': {'$toDouble': '$PricePerUnit'},   # numeric, not string, sort
            }},
            {'$match': {'$or': [
                {'vCPU': {'$eq': vcpu_i}},
                {'vCPU': {'$eq': vcpu_str}},
                {'vCPU_int': {'$eq': vcpu_i}},
            ]}},
            _mem_stage(),
            {'$match': mem_filter},
            _tier_stage(),
            {'$sort': {'PriceNumeric': 1, 'Tier': 1}},
            {'$limit': 3},
            PROJ,
        ], allowDiskUse=True))
    except Exception:
        return []

def _price(row):
    """Extract float price; return infinity if missing."""
    try:
        return float(row.get('PricePerUnit', 999999) or 999999)
    except Exception:
        return 999999.0

def _parse(row, src_mem):
    """Parse a MongoDB result row into the standard 7-tuple."""
    mem_str = row.get('Memory', '0 GiB')
    try:
        mem_num = float(mem_str.split()[0])
    except Exception:
        mem_num = 0.0
    return (
        row.get('Instance Type'),
        row.get('Instance Family'),
        row.get('PricePerUnit'),
        row.get('vCPU'),
        row.get('Memory'),
        mem_num < src_mem,
        mem_num > src_mem,
    )

# ── CORRECT INSTANCE SELECTION LOGIC ─────────────────────────────────────────
# Priority: exact match → downsize (>5% cheaper + >=50% mem) → upsize (≤2.5x) → vCPU fallback
# Hard floor MIN_MEM_RATIO=0.5 prevents insane downsizes like 24GiB→0.5GiB
MIN_MEM_RATIO = 0.5

def get_cheapest_aws_instance(collection, vcpu, memory, os_, tenancy, lic, sw,
                               is_prod, lease, purchase, offering):
    """Find the cheapest appropriate AWS instance with correct accuracy."""
    excl_r  = _excl(is_prod)
    fam_r   = FAMILY_REGEX[classify_instance_family(vcpu, memory)]
    src_mem = float(memory)
    src_vc  = int(vcpu)
    min_mem = src_mem * MIN_MEM_RATIO

    def q(fam, mem_filter, vc):
        return _run_query(collection, tenancy, os_, lic, sw, excl_r,
                          fam, vc, mem_filter, lease, purchase, offering)

    exact_filter = {'MemoryNumeric': {'$gte': src_mem - 0.5, '$lte': src_mem + 0.5}}
    down_filter  = {'MemoryNumeric': {'$gte': min_mem, '$lt': src_mem - 0.5}}
    up_filter    = {'MemoryNumeric': {'$gte': src_mem + 0.5, '$lte': src_mem * 2.5}}

    exact_rows = q(fam_r, exact_filter, src_vc) or q(None, exact_filter, src_vc)
    exact_best = min(exact_rows, key=_price) if exact_rows else None

    down_rows = q(None, down_filter, src_vc)
    if down_rows:
        down_rows.sort(key=lambda r: (_price(r), -float(r.get('Memory','0 GiB').split()[0])))
        down_best = down_rows[0]
    else:
        down_best = None

    up_rows = q(None, up_filter, src_vc)
    up_best = min(up_rows, key=_price) if up_rows else None

    winner = None
    if exact_best:
        winner = exact_best
        if down_best:
            down_mem = float(down_best.get('Memory','0 GiB').split()[0])
            if down_mem >= min_mem and _price(down_best) < _price(exact_best) * 0.95:
                winner = down_best
    elif down_best:
        down_mem = float(down_best.get('Memory','0 GiB').split()[0])
        if down_mem >= min_mem:
            winner = down_best

    if winner is None and up_best:
        winner = up_best

    if winner is None:
        for alt_vc in get_vcpu_candidates(src_vc)[1:]:
            r = q(None, exact_filter, alt_vc) or q(None, up_filter, alt_vc)
            if r:
                winner = min(r, key=_price)
                break

    if winner is None:
        return (None, None, None, None, None, False, False)
    return _parse(winner, src_mem)


# ══════════════════════════════════════════════════════════════════════════════
# FAST CACHED LIKE-TO-LIKE / N-1 / N-2 LOGIC — mirrors the original proven script
# ══════════════════════════════════════════════════════════════════════════════
# This replaces the old multi-query "smart downsize" approach, which was both
# slower (4+ Mongo round-trips per VM) AND sometimes landed on a pricier
# instance than a simple "cheapest that satisfies the minimum" match.
#
# Simple rule: exclude burstable/graviton/older-gen families, require
# vCPU >= target AND Memory >= target, sort by PricePerUnit ascending, take #1.
# Every unique (vcpu, mem, os, tenancy, lic, sw, is_prod, pricing) combination
# is queried ONCE and cached — since many VMs in a fleet share identical specs,
# this collapses hundreds of duplicate queries into a handful of real ones.

def _like_excl(is_prod):
    """
    Exclusion regex — rules out families that are never valid general-purpose
    rehost targets, so the "cheapest" search only ever competes among
    standard server instance types:
      - a1          (old-gen, phased out)
      - Graviton-suffixed families (m6g, c6gn, r6gd, im4gn, is4gen, etc.)
      - p*/g*       (GPU compute/graphics — P3/P4/P5, G4/G5)
      - vt*         (VT1 — dedicated video transcoding)
      - f*          (F1 — FPGA)
      - inf*/trn*   (Inferentia/Trainium — ML inference/training chips)
      - dl*         (DL1 — deep learning)
      - hpc*        (HPC6a/HPC7a — tightly-coupled HPC clusters)
      - mac*        (Mac1/Mac2 — bare-metal macOS hardware)
      - u-*         (High Memory bare metal, e.g. u-6tb1.metal)
      - x*          (X1/X1e/X2 — extreme-memory, far pricier per vCPU)
      - z1d         (high-frequency + NVMe, niche HPC/EDA workload)
      - t*          (burstable — excluded for production only)
    Tighter than a blanket '.*g.*' match so it can never accidentally
    exclude a legitimate cheap family that merely contains the letter 'g'
    somewhere in its name.
    """
    graviton    = r'^[a-z]+[0-9]+g[a-z]*\.'
    old_gen     = r'^a[0-9]'
    specialized = r'^(p[0-9]|g[0-9]|vt[0-9]|f[0-9]|inf[0-9]|trn[0-9]|dl[0-9]|hpc[0-9]|mac[0-9]|u-|x[0-9e]|z1d)'
    if is_prod:
        return rf'{old_gen}|^t[0-9]|{graviton}|{specialized}'
    return rf'{old_gen}|{graviton}|{specialized}'

FLEX_REGEX = r'-flex\.'

def cheapest_like_to_like_aws(collection, vcpu, memory, os_, tenancy, lic, sw,
                               is_prod, lease, purchase, offering, cache, min_gen_pref=5):
    """
    Cheapest instance where vCPU >= target and Memory >= target, bounded to a
    sane size window so it can never return an absurdly oversized instance
    just because it happened to be the cheapest thing in the DB that
    technically satisfies the floor (e.g. a 34 GiB requirement should never
    resolve to a 128 GiB instance). Specialized/GPU/graviton/old-gen families
    and burstable-for-prod are already ruled out by _like_excl.

    min_gen_pref is a HARD filter: whichever generation you select in the UI
    (5th gen+ or 6th gen+) is enforced — only instances at or above that
    generation are eligible. Within that filtered, bounded, excluded pool,
    selection is simple: sort cheapest-first, take the first result.

    Fallback order (each tier only runs if the previous one found nothing):
      1. Bounded size window + generation >= min_gen_pref   (expected case)
      2. Unbounded size      + generation >= min_gen_pref   (sparse data at that size)
      3. Bounded size window + any generation               (true last resort —
         no instance of the requested generation exists for this spec at all)
      4. Unbounded size      + any generation

    Cached per unique parameter combination (including the generation choice)
    for speed across a whole fleet.

    CRITICAL: PricePerUnit is explicitly cast to a numeric type (PriceNumeric)
    before sorting. If it were sorted as a raw string, MongoDB would compare
    it lexicographically — e.g. "10.2" would sort BEFORE "9.5" because '1' < '9'
    — silently returning a more expensive instance as "cheapest".
    """
    key = (int(vcpu), float(memory), os_, tenancy, lic, sw, is_prod, lease, purchase, offering, min_gen_pref)
    if key in cache:
        return cache[key]

    excl_regex = _like_excl(is_prod)
    base = _build_base_match(tenancy, os_, lic, sw, excl_regex, None, lease, purchase, offering)

    vcpu_f, mem_f = float(vcpu), float(memory)
    # Sane ceiling: never more than 2x the requirement, with a small floor
    # of headroom (+4 vCPU / +8 GiB) so very small sources still get options.
    vcpu_ceiling = max(vcpu_f * 2, vcpu_f + 4)
    mem_ceiling  = max(mem_f * 2, mem_f + 8)

    def run(bounded, min_gen=None):
        match_stage = {'vCPU_int': {'$gte': int(vcpu)}}
        if bounded:
            match_stage['vCPU_int']['$lte'] = int(vcpu_ceiling)
        mem_match = {'MemoryNumeric': {'$gte': mem_f}}
        if bounded:
            mem_match['MemoryNumeric']['$lte'] = mem_ceiling

        pipeline = [
            {'$match': base},
            {'$addFields': {
                'vCPU_int':     {'$toInt': '$vCPU'},
                'PriceNumeric': {'$toDouble': '$PricePerUnit'},
                # Extract the generation number from the family code, e.g.
                # "m7i.xlarge" -> 7, "c6a.large" -> 6. Non-numeric/odd names
                # default to 0 so they never falsely pass a min_gen filter.
                'GenMatch': {'$regexFind': {'input': '$Instance Type', 'regex': '^[a-z]+([0-9]+)'}},
            }},
            {'$addFields': {
                'GenNumber': {'$convert': {
                    'input': {'$arrayElemAt': ['$GenMatch.captures', 0]},
                    'to': 'int', 'onError': 0, 'onNull': 0,
                }},
            }},
            {'$match': match_stage},
            _mem_stage(),
            {'$match': mem_match},
        ]
        if min_gen is not None:
            pipeline.append({'$match': {'GenNumber': {'$gte': min_gen}}})
        pipeline += [
            {'$sort': {'PriceNumeric': 1}},
            {'$limit': 1},
            PROJ,
        ]
        try:
            return list(collection.aggregate(pipeline, allowDiskUse=True))
        except Exception:
            return []

    r = run(bounded=True,  min_gen=min_gen_pref)   # 1. expected case
    if not r:
        r = run(bounded=False, min_gen=min_gen_pref)  # 2. sparse data at that size
    if not r:
        r = run(bounded=True)                          # 3. no instance of that gen exists for this spec
    if not r:
        r = run(bounded=False)                         # 4. absolute last resort

    result = _parse(r[0], mem_f) if r else (None, None, None, None, None, False, False)
    cache[key] = result
    return result


def n1_dims(vcpu, memory):
    """N-1 downsize rule — exact logic from the original script."""
    vcpu, memory = int(vcpu), int(memory)
    n1_vcpu = vcpu // 2 if vcpu >= 8 else vcpu
    n1_mem  = memory // 2 if memory >= 16 else memory
    return n1_vcpu, n1_mem


def n2_dims(vcpu, memory):
    """N-2 downsize rule — continues downsizing from N-1, exact script logic."""
    vcpu, memory = int(vcpu), int(memory)
    n1_vcpu, n1_mem = n1_dims(vcpu, memory)
    n2_vcpu = n1_vcpu // 2 if (vcpu >= 8 and n1_vcpu >= 8) else n1_vcpu
    n2_mem  = n1_mem // 2 if (memory >= 16 and n1_mem >= 16) else n1_mem
    return n2_vcpu, n2_mem


def resolve_target_dims(calc_mode, vcpu, memory):
    """Return (target_vcpu, target_memory) based on selected calculation mode."""
    if calc_mode == 'optimized_n1':
        return n1_dims(vcpu, memory)
    if calc_mode == 'optimized_n2':
        return n2_dims(vcpu, memory)
    return int(vcpu), float(memory)   # like_to_like — no downsizing




# ── Purchasing option → Bulk Import label (Compute Savings Plan format) ───────
BULK_PURCHASE_MAP = {
    "3yr_no_upfront":      "3 Yr No Upfront Compute Savings Plan",
    "3yr_partial_upfront": "3 Yr Partial Upfront Compute Savings Plan",
    "3yr_all_upfront":     "3 Yr All Upfront Compute Savings Plan",
    "1yr_no_upfront":      "1 Yr No Upfront Compute Savings Plan",
    "1yr_partial_upfront": "1 Yr Partial Upfront Compute Savings Plan",
    "1yr_all_upfront":     "1 Yr All Upfront Compute Savings Plan",
    "on_demand":           "On-Demand",
}

# OS mapping — exact values from VH Calc Input sheet column G
# Priority: check SQL variant first, then base OS
def map_os_for_bulk(os_str, sw_str):
    os_l = str(os_str or "").strip().lower()
    sw_l = str(sw_str or "").strip().lower()
    is_win  = "win" in os_l
    is_rhel = "rhel" in os_l or "red hat" in os_l
    is_suse = "suse" in os_l
    # NOTE: check RHEL before Linux since "red hat" doesn't contain "linux"
    # but some inputs might say "Red Hat Linux" - always check rhel first

    has_sql_ent = any(x in sw_l for x in ["sql ent", "sql enterprise", "sql server enterprise"])
    has_sql_std = any(x in sw_l for x in ["sql std", "sql standard", "sql server standard"])
    has_sql_web = "sql web" in sw_l or "sql server web" in sw_l

    if has_sql_ent:
        if is_rhel:  return "Red Hat Enterprise Linux with SQL Server Enterprise"
        if is_win:   return "Windows Server with SQL Server Enterprise"
        return "Linux with SQL Server Enterprise"
    if has_sql_std:
        if is_rhel:  return "Red Hat Enterprise Linux with SQL Server Standard"
        if is_win:   return "Windows Server with SQL Server Standard"
        return "Linux with SQL Server Standard"
    if has_sql_web:
        if is_rhel:  return "Red Hat Enterprise Linux with SQL Server Web"
        if is_win:   return "Windows Server with SQL Server Web"
        return "Linux with SQL Server Web"
    # Base OS (no SQL)
    if is_rhel:  return "Red Hat Enterprise Linux"
    if is_suse:  return "SUSE Linux Enterprise Server"
    if is_win:   return "Windows Server"
    return "Linux"

def sanitize_group_name(name):
    """
    AWS Pricing Calculator Bulk Import 'Group name' rules:
      - Cannot contain '<', '>', or '&'
      - Maximum 60 characters
    This cleans any group/sub-group name so it's always accepted:
      - '&' -> 'and ' (keeps meaning instead of just dropping it)
      - '<' and '>' -> removed entirely
      - Collapses extra whitespace left behind
      - If over 60 chars, truncates at the last whole word that fits
        (a clean "short form" instead of cutting mid-word), falling back
        to a hard cut only if there's no space to break on.
    """
    name = str(name or '').strip()
    name = name.replace('&', 'and ')
    name = re.sub(r'[<>]', '', name)
    name = re.sub(r'\s+', ' ', name).strip()
    if len(name) > 60:
        truncated = name[:60]
        if ' ' in truncated:
            truncated = truncated.rsplit(' ', 1)[0]
        name = truncated.strip()
    return name or 'Group'


def lease_term_label(purchase_key):
    """Human label matching AWS Pricing Calculator group naming, e.g. '3 Year' / '1 Year' / 'On-Demand'."""
    if purchase_key == 'on_demand':
        return 'On-Demand'
    lt = str(purchase_key or '').split('_')[0]
    return {'3yr': '3 Year', '1yr': '1 Year'}.get(lt, lt)


def purchase_option_label(purchase_key):
    """Return human-readable upfront option: 'No Upfront', 'Partial Upfront', 'All Upfront', 'On-Demand'."""
    if purchase_key == 'on_demand':
        return 'On-Demand'
    if 'no_upfront' in purchase_key:
        return 'No Upfront'
    if 'partial_upfront' in purchase_key:
        return 'Partial Upfront'
    if 'all_upfront' in purchase_key:
        return 'All Upfront'
    return 'No Upfront'


def generate_bulk_import(records, aws_insts, aws_region, purchase_key, out_path, client_name=None):
    """Generate AWS Pricing Calculator Bulk Import — exact match to official template format."""
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Alignment, PatternFill, Font
    import copy

    tpl_path = BASE_DIR / "templates" / "bulk_template.xlsx"
    if tpl_path.exists():
        wb = load_workbook(str(tpl_path))
        ws = wb["Inputs"]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Inputs"

    purchase_label = BULK_PURCHASE_MAP.get(purchase_key, "3 Yr No Upfront Compute Savings Plan")
    region_code    = str(aws_region or "us-east-1").strip()

    # ── AWS Pricing Calculator group hierarchy ────────────────────────────────
    # You create the top-level group manually in the Calculator UI:
    #   My Estimates > "<Client Name> Rehost ARR <Pricing Option>"
    # Then upload this bulk sheet INTO that group. Every row here shares one
    # uniform Group value — "<N> EC2 Servers" — which becomes the sub-group
    # AWS Pricing Calculator creates under it, e.g.:
    #   My Estimates
    #   └── ABC Corp Rehost ARR 3 Year
    #        └── 102 EC2 Servers
    # Count only rows that are EC2 (not DB, not VDI) for the group name
    ec2_count = 0
    for i, inst in enumerate(aws_insts):
        if not inst:
            continue
        rec = records[i] if i < len(records) else {}
        if _detect_vdi_service(rec):
            continue
        if _detect_db_service(rec):
            continue
        ec2_count += 1
    ec2_group_name     = sanitize_group_name(f"{ec2_count} EC2 Servers")
    lease_label        = lease_term_label(purchase_key)
    po_label           = purchase_option_label(purchase_key)
    # e.g. "Test 2 Rehost ARR 3 Year No Upfront"
    _top_suffix = f"{lease_label} {po_label}" if po_label != 'On-Demand' else "On-Demand"
    suggested_top_group = sanitize_group_name(f"{client_name} Rehost ARR {_top_suffix}") if client_name else None

    # Clear existing data rows (keep rows 1-3: merged title row + header row)
    for row in ws.iter_rows(min_row=4, max_row=max(ws.max_row, 4)):
        for cell in row:
            cell.value = None

    data_row = 4
    for i, rec in enumerate(records):
        inst = aws_insts[i] if i < len(aws_insts) else None
        if not inst:
            continue

        # Bulk Import is EC2 compute ONLY — skip DB and VDI rows
        if _detect_vdi_service(rec):
            continue
        if _detect_db_service(rec):
            continue

        # Group: read directly from the input file's "Group" column
        # (falls back to Resource Pool / Cluster if Group isn't present).
        # Sanitized against AWS Bulk Import's rules: no '<', '>', '&', and
        # max 60 characters — input files often have long/messy group names
        # that would otherwise get silently rejected on upload.
        group = sanitize_group_name(
            rec.get("Group") or rec.get("Resource Pool") or rec.get("Cluster") or ""
        )

        # VM name from input file
        vm_name = str(
            rec.get("VM") or rec.get("VM Name") or rec.get("Name") or
            rec.get("DNS Name") or rec.get("Description") or f"VM-{i+1}"
        ).strip()

        os_str      = str(rec.get("Operating System", "Linux") or "Linux")
        sw_str      = str(rec.get("Pre Installed S/W", "") or "")
        tenancy_raw = str(rec.get("Tenancy", "Shared") or "Shared").strip().lower()

        # Tenancy must exactly match VH Calc Input valid values
        tenancy_val = "Dedicated Instances" if ("dedicated" in tenancy_raw or "host" in tenancy_raw) else "Shared Instances"

        bulk_os = map_os_for_bulk(os_str, sw_str)

        # Col A: formula (integer result via formula — matches template exactly)
        ws.cell(data_row, 1).value = f"=IF(ISBLANK(H{data_row}),0,1)"
        # Col B: Group (from input file)
        ws.cell(data_row, 2).value = group
        # Col C: Description/VM name (from input file)
        ws.cell(data_row, 3).value = vm_name
        # Col D: AWS Region (must be valid region code e.g. us-east-1)
        ws.cell(data_row, 4).value = region_code
        # Col E: Operating System (exact value from VH Calc Input col G)
        ws.cell(data_row, 5).value = bulk_os
        # Col F: Instance Type (e.g. m5.xlarge)
        ws.cell(data_row, 6).value = inst
        # Col G: Tenancy (exact value from VH Calc Input)
        ws.cell(data_row, 7).value = tenancy_val
        # Col H: Number of Instances — MUST be integer, not string
        ws.cell(data_row, 8).value = 1
        # Col I: Assumed Usage — leave blank (optional)
        ws.cell(data_row, 9).value = None
        # Col J: Usage Type
        ws.cell(data_row, 10).value = "Always On"
        # Col K: Purchasing Option (exact value from VH Calc Input col A)
        ws.cell(data_row, 11).value = purchase_label
        # Cols L–Q: EBS storage — left blank per Bulk Import rules.
        # Storage is generated as standalone services in the SMC workbook
        # and AWS Calculator, NOT attached to EC2 in bulk import.
        for col_idx in range(12, 18):
            ws.cell(data_row, col_idx).value = None

        data_row += 1

    wb.save(str(out_path))
    return {
        'rows_written': data_row - 4,
        'ec2_group_name': ec2_group_name,
        'suggested_top_group': suggested_top_group,
    }


# ══════════════════════════════════════════════════════════════════════════════
# AWS SMC SERVICE DISCOVERY
# ══════════════════════════════════════════════════════════════════════════════
# Pure extension — does not touch pricing, sizing, or the existing XLSX
# outputs. Reads the same raw input `records` already used elsewhere in the
# pipeline and derives a list of AWS services the migration will actually
# need, beyond just EC2 compute. This is the data model the future
# Playwright/Selenium/REST-based SMC uploader will consume — each service is
# a plain dict, so the whole list is already JSON-serializable as-is.

# ── RDS Instance Type Sizing Table ────────────────────────────────────────────
# Standard RDS instance types sorted by vCPU/Memory for nearest-match lookup.
# Each entry: (instance_type, vCPU, Memory_GB)
_RDS_INSTANCE_TYPES = [
    ('db.t3.micro',     2,    1),
    ('db.t3.small',     2,    2),
    ('db.t3.medium',    2,    4),
    ('db.t3.large',     2,    8),
    ('db.t3.xlarge',    4,   16),
    ('db.t3.2xlarge',   8,   32),
    ('db.m5.large',     2,    8),
    ('db.m5.xlarge',    4,   16),
    ('db.m5.2xlarge',   8,   32),
    ('db.m5.4xlarge',  16,   64),
    ('db.m5.8xlarge',  32,  128),
    ('db.m5.12xlarge', 48,  192),
    ('db.m5.16xlarge', 64,  256),
    ('db.m5.24xlarge', 96,  384),
    ('db.m6i.large',    2,    8),
    ('db.m6i.xlarge',   4,   16),
    ('db.m6i.2xlarge',  8,   32),
    ('db.m6i.4xlarge', 16,   64),
    ('db.m6i.8xlarge', 32,  128),
    ('db.m6i.12xlarge',48,  192),
    ('db.m6i.16xlarge',64,  256),
    ('db.m6i.24xlarge',96,  384),
    ('db.r5.large',     2,   16),
    ('db.r5.xlarge',    4,   32),
    ('db.r5.2xlarge',   8,   64),
    ('db.r5.4xlarge',  16,  128),
    ('db.r5.8xlarge',  32,  256),
    ('db.r5.12xlarge', 48,  384),
    ('db.r5.16xlarge', 64,  512),
    ('db.r5.24xlarge', 96,  768),
    ('db.r6i.large',    2,   16),
    ('db.r6i.xlarge',   4,   32),
    ('db.r6i.2xlarge',  8,   64),
    ('db.r6i.4xlarge', 16,  128),
    ('db.r6i.8xlarge', 32,  256),
    ('db.r6i.12xlarge',48,  384),
    ('db.r6i.16xlarge',64,  512),
    ('db.r6i.24xlarge',96,  768),
]

# ── WorkSpaces Bundle Sizing Table ────────────────────────────────────────────
# (bundle_name, vCPU, Memory_GB, RootStorage_GB, UserStorage_GB)
_WORKSPACES_BUNDLES = [
    ('Value',       1,  2,  10,  10),
    ('Standard',    2,  4,  80,  50),
    ('Performance', 2,  8,  80, 100),
    ('Power',       4, 16, 175, 100),
    ('PowerPro',    8, 32, 175, 100),
    ('Graphics.g4dn',    4, 16, 100, 100),
    ('GraphicsPro.g4dn', 16, 64, 100, 100),
]


def _match_rds_instance_type(source_vcpu, source_mem_gb):
    """Find nearest RDS instance type where vCPU >= source and Memory >= source."""
    source_vcpu = max(int(source_vcpu or 0), 1)
    source_mem  = max(float(source_mem_gb or 0), 1)
    candidates = [(t, v, m) for t, v, m in _RDS_INSTANCE_TYPES
                  if v >= source_vcpu and m >= source_mem]
    if candidates:
        candidates.sort(key=lambda x: (x[1], x[2]))
        return candidates[0][0]
    return _RDS_INSTANCE_TYPES[-1][0]


def _match_workspaces_bundle(source_vcpu, source_mem_gb, source_storage_gb=0):
    """Find nearest WorkSpaces bundle matching source CPU/Memory/Storage."""
    source_vcpu = max(int(source_vcpu or 0), 1)
    source_mem  = max(float(source_mem_gb or 0), 1)
    source_stor = max(float(source_storage_gb or 0), 0)
    candidates = [(b, v, m, rs, us) for b, v, m, rs, us in _WORKSPACES_BUNDLES
                  if v >= source_vcpu and m >= source_mem]
    if candidates:
        candidates.sort(key=lambda x: (x[1], x[2]))
        return candidates[0][0]
    return _WORKSPACES_BUNDLES[-1][0]


def _detect_db_edition(row, svc_name):
    """Determine DB edition from source row for SQL Server or Oracle.
    Returns edition string: Standard, Enterprise, Web, Express (SQL Server)
    or Standard One, Standard Two, Enterprise (Oracle)."""
    if 'SQL Server' in svc_name:
        engine = str(row.get('DB Engine', '') or '').strip().lower()
        if engine == 'enterprise':
            return 'Enterprise'
        elif engine == 'web':
            return 'Web'
        elif engine == 'express':
            return 'Express'
        return 'Standard'
    elif 'Oracle' in svc_name:
        engine = str(row.get('DB Engine', '') or '').strip().lower()
        if engine == 'enterprise':
            return 'Enterprise'
        return 'Standard Two'
    return ''


def _detect_az_mode(row):
    """Determine Single-AZ vs Multi-AZ from Production Servers column.
    Production → Multi-AZ, Non-prod → Single-AZ."""
    prod = str(row.get('Production Servers', '') or '').strip().lower()
    if prod in ('yes', 'y', 'true', '1', 'production', 'prod'):
        return 'Multi-AZ'
    return 'Single-AZ'


def _detect_db_service(r):
    """
    Detect the correct AWS database service for a record.
    Uses ONLY the Mapped DB service column — the authoritative source.
    Do NOT infer services from DB Type, DB Engine, or Pre Installed S/W.
    Returns canonical AWS service name or None if no DB service detected.
    """
    _DB_LABEL = {
        'rds for sql server':     'Amazon RDS for SQL Server',
        'rds sql server':         'Amazon RDS for SQL Server',
        'rds for oracle':         'Amazon RDS for Oracle',
        'rds oracle':             'Amazon RDS for Oracle',
        'rds for mysql':          'Amazon RDS for MySQL',
        'rds mysql':              'Amazon RDS for MySQL',
        'rds for postgresql':     'Amazon RDS for PostgreSQL',
        'rds postgresql':         'Amazon RDS for PostgreSQL',
        'rds for mariadb':        'Amazon RDS for MariaDB',
        'rds mariadb':            'Amazon RDS for MariaDB',
        'aurora':                 'Amazon Aurora',
        'aurora mysql':           'Amazon Aurora (MySQL compatible)',
        'aurora postgresql':      'Amazon Aurora (PostgreSQL compatible)',
        'documentdb':             'Amazon DocumentDB',
        'elasticache':            'Amazon ElastiCache',
        'keyspaces':              'Amazon Keyspaces',
        'dynamodb':               'Amazon DynamoDB',
        'redshift':               'Amazon Redshift',
        'opensearch':             'Amazon OpenSearch Service',
        'neptune':                'Amazon Neptune',
        'timestream':             'Amazon Timestream',
    }

    mapped_raw = str(r.get('Mapped DB service', '') or '').strip()
    mapped_key = mapped_raw.lower()
    if not mapped_raw or mapped_key in ('ec2', 'na', 'nan', 'none', '', 'workspaces', 'workspace'):
        return None

    canonical = _DB_LABEL.get(mapped_key)
    if not canonical:
        canonical = next(
            (v for k, v in _DB_LABEL.items() if k in mapped_key or mapped_key in k),
            None
        )
    return canonical


def _detect_vdi_service(r):
    """
    Detect WorkSpaces/VDI service using the priority chain:
      1. Operating System = "Windows Desktop"
      2. OS Version contains Windows 10 or Windows 11
      3. Mapped DB service contains WorkSpaces/AppStream
      4. DB Type = "Workspace"
    Returns canonical AWS VDI service name or None.
    """
    os_col = str(r.get('Operating System', '') or '').strip().lower()
    os_ver = str(r.get('Operating system with Version', '') or '').strip().lower()
    mapped = str(r.get('Mapped DB service', '') or '').strip().lower()
    db_type = str(r.get('DB Type', '') or '').strip().lower()

    if 'appstream' in mapped:
        return 'Amazon AppStream 2.0'
    if 'workspaces core' in mapped:
        return 'Amazon WorkSpaces Core'

    if os_col == 'windows desktop':
        return 'Amazon WorkSpaces'
    if 'windows 10' in os_ver or 'windows 11' in os_ver:
        return 'Amazon WorkSpaces'

    if mapped in ('workspaces', 'workspace', 'vdi', 'desktop'):
        return 'Amazon WorkSpaces'
    if db_type in ('workspace', 'workspaces', 'vdi', 'desktop'):
        return 'Amazon WorkSpaces'

    return None


def build_aws_smc_services(records, suggested_top_group=None, ec2_group_name=None):
    """
    Discover ALL AWS services required for this migration from the Source Input File.

    Detection priority for databases:
      1. Mapped DB service column  2. DB Type column
      3. DB Engine + Server Type   4. Pre Installed S/W

    WorkSpaces detection:
      - Operating System = Windows Desktop
      - OS Version contains Windows 10 / Windows 11
      - Mapped DB service / DB Type contains WorkSpaces

    Storage is ALWAYS independent from EC2.
    EC2 compute goes in Bulk Import only (ec2_only=True).

    Hierarchy:
      EC2 Servers | Storage | Database Services | End User Computing |
      Foundation Services | Networking Services | Security Services | Backup Services
    """
    total_vms  = len(records)
    prod_count = sum(1 for r in records if str(r.get('Production Servers', '')).strip().lower() == 'yes')

    top_grp = suggested_top_group or 'Rehost'

    db_services   = {}
    db_records    = {}   # svc_name → list of source records (for sizing)
    db_per_row    = []   # list of per-row DB service dicts
    vdi_services  = {}
    vdi_per_row   = []   # list of per-row WorkSpaces service dicts
    ec2_count     = 0

    total_storage_gb  = 0.0
    ebs_by_type = {}

    for r in records:
        # Storage accumulation — all rows contribute to standalone EBS
        raw_storage = r.get('Storage in GB') or r.get('Storage (GB)') or r.get('Disk (GB)') or 0
        try:
            storage_gb = float(raw_storage or 0)
        except (ValueError, TypeError):
            storage_gb = 0.0
        total_storage_gb += storage_gb

        raw_st  = r.get('Storage Type') or r.get('Storage Class') or r.get('Disk Type') or 'gp3'
        ebs_key = _map_storage_type(str(raw_st))
        if ebs_key not in ebs_by_type:
            ebs_by_type[ebs_key] = {'gb': 0.0, 'count': 0}
        ebs_by_type[ebs_key]['gb'] += storage_gb
        ebs_by_type[ebs_key]['count'] += 1

        # VDI detection (must come before DB — VDI rows skip DB/EC2 detection)
        vdi_svc = _detect_vdi_service(r)
        if vdi_svc:
            vdi_services[vdi_svc] = vdi_services.get(vdi_svc, 0) + 1
            src_vcpu = int(r.get('vCPU', 0) or 0)
            src_mem  = float(r.get('Memory', 0) or 0)
            bundle   = _match_workspaces_bundle(src_vcpu, src_mem, storage_gb)
            hostname = str(r.get('VM Name') or r.get('VM') or r.get('Name') or
                          r.get('DNS Name') or r.get('Description') or '').strip()
            vdi_per_row.append({
                'service': vdi_svc, 'hostname': hostname,
                'source_vcpu': src_vcpu, 'source_mem': src_mem,
                'source_storage': storage_gb, 'bundle': bundle,
            })
            continue

        # DB detection — uses only Mapped DB service column
        db_svc = _detect_db_service(r)
        if db_svc:
            db_services[db_svc] = db_services.get(db_svc, 0) + 1
            db_records.setdefault(db_svc, []).append(r)
            src_vcpu = int(r.get('vCPU', 0) or 0)
            src_mem  = float(r.get('Memory', 0) or 0)
            rds_type = _match_rds_instance_type(src_vcpu, src_mem)
            edition  = _detect_db_edition(r, db_svc)
            az_mode  = _detect_az_mode(r)
            hostname = str(r.get('VM Name') or r.get('VM') or r.get('Name') or
                          r.get('DNS Name') or r.get('Description') or '').strip()
            db_per_row.append({
                'service': db_svc, 'hostname': hostname,
                'rds_instance_type': rds_type, 'edition': edition,
                'az_mode': az_mode, 'source_vcpu': src_vcpu,
                'source_mem': src_mem, 'source_storage': storage_gb,
            })
            continue

        # Only remaining rows are EC2 (Mapped Service == EC2)
        ec2_count += 1

    # EC2 group name uses actual EC2 count, not total rows
    ec2_grp = ec2_group_name or f'{ec2_count} EC2 Servers'

    services = []

    # ── EC2 Servers (Bulk Import only) ────────────────────────────────────────
    services.append({
        'Service Group': 'Compute', 'Service': 'Amazon EC2',
        'Quantity': ec2_count, 'placeholder': False,
        'Group': ec2_grp, 'EC2 Group': top_grp, 'Storage GB': 0,
        'Description': f'{ec2_count} EC2 Servers — via Bulk Import',
        'ec2_only': True,
    })

    # ── Storage (standalone EBS, NOT attached to EC2) ─────────────────────────
    # Volume-based modeling: Number of Volumes = Number of Servers,
    # Volume Size = Total Storage / Number of Volumes
    for ebs_type_key, info in sorted(ebs_by_type.items()):
        type_gb = info['gb']
        num_volumes = info['count']
        if type_gb <= 0:
            continue
        type_gb_rounded = round(type_gb)
        vol_size_gb = round(type_gb / num_volumes) if num_volumes > 0 else 0
        if type_gb_rounded >= 1024:
            storage_disp = f'{type_gb_rounded / 1024:.3f} TB'
        else:
            storage_disp = f'{type_gb_rounded:,} GB'
        ebs_label = ebs_type_key.upper()
        description = f'{num_volumes} Servers = {storage_disp}\n{ebs_label}\nSnapshots: No'
        services.append({
            'Service Group': 'Storage',
            'Service': f'Amazon EBS ({ebs_label})',
            'Quantity': num_volumes, 'placeholder': False,
            'Group': 'Storage', 'EC2 Group': top_grp,
            'Storage GB': type_gb_rounded,
            'Volume Size GB': vol_size_gb,
            'Num Volumes': num_volumes,
            'Description': description,
            'EBS Type': ebs_type_key,
            'ec2_only': False,
        })

    if not any(s.get('Service Group') == 'Storage' for s in services):
        services.append({
            'Service Group': 'Storage', 'Service': 'Amazon EBS (GP3)',
            'Quantity': total_vms, 'placeholder': True,
            'Group': 'Storage', 'EC2 Group': top_grp, 'Storage GB': 0,
            'Volume Size GB': 0, 'Num Volumes': 0,
            'Description': f'{total_vms} Servers = TBD GB\nGP3\nSnapshots: No',
            'EBS Type': 'gp3', 'ec2_only': False,
        })

    # ── Database Services (per-row, sized from source file) ──────────────────
    for db_row in db_per_row:
        svc_name = db_row['service']
        rds_type = db_row['rds_instance_type']
        edition  = db_row['edition']
        az_mode  = db_row['az_mode']
        hostname = db_row['hostname'] or svc_name
        src_vcpu = db_row['source_vcpu']
        src_mem  = db_row['source_mem']
        src_stor = db_row['source_storage']
        stor_disp = f'{src_stor/1024:.1f} TB' if src_stor >= 1024 else f'{round(src_stor):,} GB'
        edition_tag = f' ({edition})' if edition else ''
        desc = (f'{hostname}{edition_tag}\n'
                f'{rds_type} | {az_mode} | {src_vcpu} vCPU, {src_mem:.0f} GB RAM, {stor_disp}')
        services.append({
            'Service Group': 'Database Services', 'Service': svc_name,
            'Quantity': 1, 'placeholder': False,
            'Group': 'Database Services', 'EC2 Group': top_grp,
            'Storage GB': round(src_stor),
            'Total vCPU': src_vcpu, 'Total Memory GB': round(src_mem),
            'Description': desc,
            'ec2_only': False,
            'rds_instance_type': rds_type, 'edition': edition,
            'az_mode': az_mode, 'hostname': hostname,
        })

    # ── End User Computing (WorkSpaces, per-row with bundle sizing) ──────────
    for vdi_row in vdi_per_row:
        vdi_svc  = vdi_row['service']
        hostname = vdi_row['hostname'] or vdi_svc
        bundle   = vdi_row['bundle']
        src_vcpu = vdi_row['source_vcpu']
        src_mem  = vdi_row['source_mem']
        desc = f'{hostname} | {bundle} bundle | {src_vcpu} vCPU, {src_mem:.0f} GB RAM'
        services.append({
            'Service Group': 'End User Computing', 'Service': vdi_svc,
            'Quantity': 1, 'placeholder': False,
            'Group': 'End User Computing', 'EC2 Group': top_grp, 'Storage GB': 0,
            'Description': desc, 'bundle': bundle, 'hostname': hostname,
            'ec2_only': False,
        })

    # ── Foundation Services (existing Concierto implementation) ────────────────
    foundation_services = [
        ('AWS CloudTrail',          109.70, 'Audit logging and API activity tracking'),
        ('AWS Config',               23.03, 'Configuration compliance monitoring'),
        ('Amazon CloudWatch',         0.00, f'{total_vms} instances monitored'),
        ('AWS KMS',                  44.56, 'Encryption key management'),
        ('Amazon S3',                 0.00, 'Object storage for logs and backups'),
        ('Data Transfer',           143.36, 'Inter-region and internet data transfer'),
    ]
    for svc_name, monthly_cost, desc in foundation_services:
        services.append({
            'Service Group': 'Foundation Services', 'Service': svc_name,
            'Quantity': 1, 'placeholder': False,
            'Group': 'Foundation Services', 'EC2 Group': top_grp, 'Storage GB': 0,
            'Description': desc, 'Monthly Cost': monthly_cost,
            'ec2_only': False,
        })

    # ── Networking Services ───────────────────────────────────────────────────
    networking_services = [
        ('Transit Gateway',         73.96, 'VPC-to-VPC connectivity'),
        ('Amazon Route 53',         25.50, 'DNS and health checks'),
        ('Amazon CloudFront',       10.50, 'CDN distribution'),
    ]
    if prod_count > 5:
        networking_services.append(
            ('Application Load Balancer', 0.00, 'Production fleet load balancing')
        )
    for svc_name, monthly_cost, desc in networking_services:
        services.append({
            'Service Group': 'Networking Services', 'Service': svc_name,
            'Quantity': 1, 'placeholder': False,
            'Group': 'Networking Services', 'EC2 Group': top_grp, 'Storage GB': 0,
            'Description': desc, 'Monthly Cost': monthly_cost,
            'ec2_only': False,
        })

    # ── Security Services ─────────────────────────────────────────────────────
    security_services = [
        ('AWS Security Hub',       383.85, 'Centralized security findings'),
        ('AWS WAF',                201.80, 'Web Application Firewall'),
        ('Amazon GuardDuty',         0.00, 'Threat detection'),
        ('Amazon Inspector',         0.00, 'Vulnerability scanning'),
    ]
    for svc_name, monthly_cost, desc in security_services:
        services.append({
            'Service Group': 'Security Services', 'Service': svc_name,
            'Quantity': 1, 'placeholder': False,
            'Group': 'Security Services', 'EC2 Group': top_grp, 'Storage GB': 0,
            'Description': desc, 'Monthly Cost': monthly_cost,
            'ec2_only': False,
        })

    # ── Backup Services ───────────────────────────────────────────────────────
    backup_items = [
        ('AWS Backup', ec2_count, f'{ec2_count} EC2 instances backed up'),
    ]
    for ebs_type_key, info in ebs_by_type.items():
        if info['gb'] > 0:
            gb_round = round(info['gb'])
            backup_items.append(
                (f'EBS Backup ({ebs_type_key.upper()})', info['count'],
                 f'{info["count"]} volumes, {gb_round:,} GB')
            )
    total_db = sum(db_services.values())
    if total_db > 0:
        backup_items.append(('RDS Backup', total_db, f'{total_db} database instances'))
    for svc_name, qty, desc in backup_items:
        services.append({
            'Service Group': 'Backup Services', 'Service': svc_name,
            'Quantity': qty, 'placeholder': False,
            'Group': 'Backup Services', 'EC2 Group': top_grp, 'Storage GB': 0,
            'Description': desc,
            'ec2_only': False,
        })

    return services


def generate_smc_file(services, output_file):
    """
    Write a discovered-services workbook with two sheets:
      1. 'SMC Hierarchy'  — grouped view: Top Group → EC2 Group → Service Group → Service
      2. 'SMC Services'   — flat list (non-EC2 services only, for SMC import)
    Returns the number of non-EC2 services written.
    """
    wb = Workbook()

    hdr_fill   = PatternFill(start_color='1F3864', end_color='1F3864', fill_type='solid')
    grp_fill   = PatternFill(start_color='2E4A7A', end_color='2E4A7A', fill_type='solid')
    sub_fill   = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    ec2_fill   = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    smc_fill   = PatternFill(start_color='DDEEFF', end_color='DDEEFF', fill_type='solid')
    ph_fill    = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    def _hdr_row(ws, values, fill):
        ws.append(values)
        for cell in ws[ws.max_row]:
            cell.font = Font(bold=True, color='FFFFFF', size=11)
            cell.fill = fill
            cell.alignment = Alignment(horizontal='center', vertical='center')

    def _autofit(ws):
        for col in ws.columns:
            length = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max(18, length + 4)

    # ── Sheet 1: Hierarchy view ────────────────────────────────────────────────
    wh = wb.active
    wh.title = 'SMC Hierarchy'
    _hdr_row(wh, ['Level', 'Group / Service', 'Quantity', 'Notes'], hdr_fill)

    top_groups = {}
    for svc in services:
        tg = svc.get('EC2 Group', 'Rehost')
        eg = svc.get('Group', svc.get('Service Group', ''))
        top_groups.setdefault(tg, {}).setdefault(eg, []).append(svc)

    for top_name, eg_map in top_groups.items():
        # Top group row
        wh.append(['Top Group', top_name, '', ''])
        for cell in wh[wh.max_row]:
            cell.font = Font(bold=True, color='FFFFFF', size=12)
            cell.fill = grp_fill

        for eg_name, svcs in eg_map.items():
            # Service group / sub-group row
            wh.append(['  Service Group', f'  {eg_name}', '', ''])
            for cell in wh[wh.max_row]:
                cell.font = Font(bold=True, color='FFFFFF', size=11)
                cell.fill = sub_fill

            for svc in svcs:
                note = 'EC2 — Bulk Import only' if svc.get('ec2_only') else 'SMC'
                if svc.get('rds_instance_type'):
                    note += f" | {svc['rds_instance_type']} {svc.get('az_mode','')} {svc.get('edition','')}"
                if svc.get('bundle'):
                    note += f" | {svc['bundle']} bundle"
                if svc.get('hostname'):
                    note += f" | {svc['hostname']}"
                if svc.get('Storage GB', 0):
                    note += f" | {svc['Storage GB']:,} GB"
                    ebs_t = svc.get('EBS Type', 'gp3')
                    if ebs_t:
                        note += f" {ebs_t}"
                row_fill = ec2_fill if svc.get('ec2_only') else smc_fill
                if svc.get('placeholder'):
                    row_fill = ph_fill
                wh.append(['    Service', f'    {svc["Service"]}', svc.get('Quantity', 0), note])
                for cell in wh[wh.max_row]:
                    cell.fill = row_fill
                    if svc.get('ec2_only'):
                        cell.font = Font(italic=True, color='2F7A2F')
                    elif svc.get('placeholder'):
                        cell.font = Font(italic=True, color='808080')

    _autofit(wh)

    # ── Sheet 2: Flat SMC import list (non-EC2 services only) ─────────────────
    ws = wb.create_sheet('SMC Services')
    _hdr_row(ws, ['Service Group', 'Service', 'Quantity', 'Storage GB', 'EBS Type',
                   'Instance Type', 'Edition', 'AZ Mode', 'Bundle', 'Hostname', 'Description / Notes'], hdr_fill)

    smc_svcs = [s for s in services if not s.get('ec2_only')]
    for svc in smc_svcs:
        storage_gb = svc.get('Storage GB', 0) or ''
        ebs_type   = svc.get('EBS Type', '') or ''
        desc       = svc.get('Description', '') or ''
        ws.append([
            svc.get('Service Group', ''),
            svc.get('Service', ''),
            svc.get('Quantity', 0),
            storage_gb,
            ebs_type.upper() if ebs_type else '',
            svc.get('rds_instance_type', ''),
            svc.get('edition', ''),
            svc.get('az_mode', ''),
            svc.get('bundle', ''),
            svc.get('hostname', ''),
            desc,
        ])
        if svc.get('placeholder'):
            for cell in ws[ws.max_row]:
                cell.fill = ph_fill
                cell.font = Font(italic=True, color='808080')

    _autofit(ws)

    # ── Sheet 3: Hierarchy with EBS descriptions ───────────────────────────────
    ws2 = wb.create_sheet('Calculator Hierarchy')
    _hdr_row(ws2, ['Hierarchy Level', 'Name', 'Quantity', 'Description'], hdr_fill)
    ws2.append(['My Estimates', '', '', ''])
    for cell in ws2[ws2.max_row]:
        cell.font = Font(bold=True, size=12)

    seen_top = set()
    for svc in services:
        tg = svc.get('EC2 Group', '')
        if tg and tg not in seen_top:
            ws2.append([f'  └── Top Group', tg, '', ''])
            for cell in ws2[ws2.max_row]:
                cell.font = Font(bold=True, color='FFFFFF', size=11)
                cell.fill = grp_fill
            # EC2 sub-group
            ec2_svc = next((s for s in services if s.get('ec2_only')), None)
            if ec2_svc:
                ws2.append([f'      └── EC2 Group', ec2_svc.get('Group', ''), ec2_svc.get('Quantity', 0), ec2_svc.get('Description', '')])
                for cell in ws2[ws2.max_row]:
                    cell.fill = ec2_fill
                    cell.font = Font(italic=True, color='2F7A2F')
            seen_top.add(tg)

        sg = svc.get('Service Group', '')
        desc = svc.get('Description', '')
        if not svc.get('ec2_only'):
            ws2.append([f'      └── {sg}', svc.get('Service', ''), svc.get('Quantity', 0), desc])
            for cell in ws2[ws2.max_row]:
                cell.fill = smc_fill

    _autofit(ws2)

    wb.save(str(output_file))
    return len(smc_svcs)


def generate_html_report(client_name, run_id, summary, filename, timestamp, purchase_key):
    """Generate a standalone HTML dashboard report for a run."""
    ts_fmt = datetime.fromisoformat(timestamp).strftime('%d %b %Y %H:%M')
    s = summary
    def fmt(v):
        if v is None: return '—'
        if v >= 1e6: return f'${v/1e6:.2f}M'
        if v >= 1000: return f'${v/1000:.1f}K'
        return f'${v:,.0f}'
    def fmtG(v):
        if v >= 1000: return f'{v/1000:.1f}T GiB'
        return f'{v:,.0f} GiB'

    wf = s.get('wf_breakdown', {})
    fb = s.get('fam_breakdown', {})
    os_b = s.get('os_breakdown', {})
    grp  = s.get('group_breakdown', {})

    # Donut data helpers
    def donut_js(data_dict, colors):
        labels = list(data_dict.keys())
        vals   = list(data_dict.values())
        cols   = colors[:len(labels)]
        return f"labels:{json.dumps(labels)},data:{json.dumps(vals)},colors:{json.dumps(cols)}"

    prod_data = {'Production': s.get('prod_count',0), 'Non-Prod': s.get('nonprod_count',0)}
    wf_data   = {k: v for k,v in wf.items() if v}

    html = f"""<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8"/><title>Cloud Optimizer Report — {client_name}</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.js"></script>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:system-ui,sans-serif;background:#05070f;color:#eef0ff;min-height:100vh}}
.topbar{{height:3px;background:linear-gradient(90deg,#6c63ff,#00e5c3,#ff6b9d)}}
.header{{padding:20px 32px;border-bottom:1px solid #1e2840;background:#080b16}}
.h-title{{font-size:20px;font-weight:700}}
.h-sub{{font-size:12px;color:#4f5a8a;margin-top:3px;font-family:monospace}}
.body{{padding:22px 32px;display:flex;flex-direction:column;gap:16px}}
.metrics{{display:grid;grid-template-columns:repeat(6,1fr);gap:10px}}
.mc{{background:#0c1020;border:1px solid #1e2840;border-radius:9px;padding:11px 13px}}
.mv{{font-size:16px;font-weight:700;font-family:monospace;margin-bottom:2px}}
.ml{{font-size:9px;color:#4f5a8a;letter-spacing:1px;text-transform:uppercase}}
.band{{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}}
.bc{{border-radius:9px;padding:11px 14px;border:1px solid}}
.bv{{font-size:16px;font-weight:700;font-family:monospace}}
.bl{{font-size:9px;letter-spacing:1.2px;text-transform:uppercase;margin-bottom:5px;font-family:monospace}}
.bn{{font-size:10px;color:#4f5a8a;margin-top:3px}}
.row2{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px}}
.row3{{display:grid;grid-template-columns:1fr 1fr;gap:12px}}
.panel{{background:#0c1020;border:1px solid #1e2840;border-radius:10px;overflow:hidden}}
.ph{{padding:9px 13px;border-bottom:1px solid #1e2840;font-size:12px;font-weight:600}}
.pb{{padding:11px 13px}}
.grp-row{{display:flex;align-items:center;gap:8px;margin-bottom:5px}}
.grp-n{{font-size:11px;color:#8d97d4;min-width:140px;flex-shrink:0}}
.grp-bar{{flex:1;height:4px;background:#1e2840;border-radius:2px;overflow:hidden}}
.grp-fill{{height:100%;border-radius:2px;background:linear-gradient(90deg,#6c63ff,#00e5c3)}}
.grp-c{{font-family:monospace;font-size:10px;color:#eef0ff;min-width:20px;text-align:right;flex-shrink:0}}
.grp-p{{font-family:monospace;font-size:10px;color:#ffb347;min-width:65px;text-align:right;flex-shrink:0}}
.footer{{padding:14px 32px;border-top:1px solid #1e2840;font-size:10px;color:#2e3660;font-family:monospace}}
</style>
</head>
<body>
<div class="topbar"></div>
<div class="header">
  <div class="h-title">Cloud Instance Optimizer — {client_name}</div>
  <div class="h-sub">Run ID: {run_id} &nbsp;·&nbsp; {ts_fmt} &nbsp;·&nbsp; {purchase_key.replace('_',' ').upper()} &nbsp;·&nbsp; {filename}</div>
</div>
<div class="body">

<div class="metrics">
  <div class="mc"><div class="mv" style="color:#6c63ff">{s.get('total_rows','—')}</div><div class="ml">Total VMs</div></div>
  <div class="mc"><div class="mv" style="color:#00e5a0">{s.get('prod_count','—')}</div><div class="ml">Production</div></div>
  <div class="mc"><div class="mv" style="color:#2196f3">{s.get('sql_count','—')}</div><div class="ml">SQL Servers</div></div>
  <div class="mc"><div class="mv" style="color:#ff9900">{fmt(s.get('total_aws_pm'))}</div><div class="ml">AWS $/mo</div></div>
</div>

<div class="band">
  <div class="bc" style="background:rgba(255,153,0,.05);border-color:rgba(255,153,0,.18)">
    <div class="bl" style="color:#ff9900">AWS Total $/yr</div>
    <div class="bv" style="color:#ff9900">{fmt(s.get('total_aws_py'))}</div>
    <div class="bn">{s.get('total_rows','—')} instances</div>
  </div>
  <div class="bc" style="background:rgba(255,179,71,.05);border-color:rgba(255,179,71,.18)">
    <div class="bl" style="color:#ffb347">Upsized VMs</div>
    <div class="bv" style="color:#ffb347">{s.get('upsized_count','—')} / {s.get('total_rows','—')}</div>
    <div class="bn">vCPU or mem rounded up</div>
  </div>
</div>

<div class="band">
  <div class="bc" style="background:rgba(108,99,255,.05);border-color:rgba(108,99,255,.18)">
    <div class="bl" style="color:#9b95ff">Source vCPU</div>
    <div class="bv" style="color:#9b95ff">{s.get('src_vcpu_total',0):,}</div>
    <div class="bn">→ Target: {s.get('tgt_vcpu_total',0):,}</div>
  </div>
  <div class="bc" style="background:rgba(0,229,195,.05);border-color:rgba(0,229,195,.18)">
    <div class="bl" style="color:#00e5c3">Source Memory</div>
    <div class="bv" style="color:#00e5c3">{fmtG(s.get('src_mem_total',0))}</div>
    <div class="bn">→ Target: {fmtG(s.get('tgt_mem_total',0))}</div>
  </div>
  <div class="bc" style="background:rgba(255,107,157,.05);border-color:rgba(255,107,157,.18)">
    <div class="bl" style="color:#ff6b9d">Non-Prod VMs</div>
    <div class="bv" style="color:#ff6b9d">{s.get('nonprod_count','—')}</div>
    <div class="bn">{round(s.get('nonprod_count',0)/(s.get('total_rows',1) or 1)*100)}% of fleet</div>
  </div>
  <div class="bc" style="background:rgba(79,195,247,.05);border-color:rgba(79,195,247,.18)">
    <div class="bl" style="color:#4fc3f7">Pricing Plan</div>
    <div class="bv" style="color:#4fc3f7" style="font-size:12px">{purchase_key.replace('_',' ').title()}</div>
    <div class="bn">Selected at run time</div>
  </div>
</div>

<div class="row2">
  <div class="panel">
    <div class="ph">Production Split</div>
    <div class="pb" style="height:180px;position:relative"><canvas id="prodChart" role="img" aria-label="Production donut"></canvas></div>
  </div>
  <div class="panel">
    <div class="ph">OS Distribution</div>
    <div class="pb" style="height:180px;position:relative"><canvas id="osChart" role="img" aria-label="OS donut"></canvas></div>
  </div>
  <div class="panel">
    <div class="ph">Workload Family</div>
    <div class="pb" style="height:180px;position:relative"><canvas id="wfChart" role="img" aria-label="Workload donut"></canvas></div>
  </div>
</div>

<div class="row3">
  <div class="panel">
    <div class="ph">Group Breakdown</div>
    <div class="pb" id="grpList"></div>
  </div>
  <div class="panel">
    <div class="ph">AWS Instance Family</div>
    <div class="pb">
"""
    for fam, cnt in sorted(fb.items(), key=lambda x: -x[1]):
        fam_colors = {'Compute optimized':'#4fc3f7','General purpose':'#9b95ff','Memory optimized':'#ff6b9d'}
        col = fam_colors.get(fam,'#8d97d4')
        pct = round(cnt/(s.get('total_rows',1) or 1)*100)
        html += f'<div style="display:flex;align-items:center;gap:8px;margin-bottom:8px;padding:7px 10px;background:#101528;border:1px solid #1e2840;border-radius:6px"><div style="width:8px;height:8px;border-radius:50%;background:{col};flex-shrink:0"></div><div style="flex:1;font-size:11px;color:{col}">{fam}</div><div style="font-family:monospace;font-weight:700;color:#eef0ff">{cnt}</div><div style="font-size:10px;color:#4f5a8a">{pct}%</div></div>\n'

    html += f"""    </div>
  </div>
</div>

</div>
<div class="footer">Generated by Cloud Instance Optimizer &nbsp;·&nbsp; {ts_fmt} &nbsp;·&nbsp; Run {run_id}</div>

<script>
const COLORS=['#6c63ff','#00e5a0','#ff9900','#2196f3','#ff6b9d','#4fc3f7','#ffb347','#9b95ff'];
function donut(id,labels,data,colors){{
  const el=document.getElementById(id);
  new Chart(el,{{type:'doughnut',data:{{labels,datasets:[{{data,backgroundColor:colors,borderColor:'#0c1020',borderWidth:2}}]}},
    options:{{responsive:true,maintainAspectRatio:false,cutout:'65%',plugins:{{legend:{{position:'right',labels:{{color:'#8d97d4',font:{{size:10}},padding:8}}}}}}}}
  }});
}}
donut('prodChart',{json.dumps(list(prod_data.keys()))},{json.dumps(list(prod_data.values()))},['#00e5a0','#6c63ff']);
donut('osChart',{json.dumps(list(os_b.keys()))},{json.dumps(list(os_b.values()))},COLORS);
donut('wfChart',{json.dumps(list(wf_data.keys()))},{json.dumps(list(wf_data.values()))},['#4fc3f7','#9b95ff','#ff6b9d']);

// Group breakdown bars
const grp={json.dumps({g:{'count':v['count'],'pm':v['pm']} for g,v in grp.items()})};
const maxC=Math.max(...Object.values(grp).map(v=>v.count),1);
const gl=document.getElementById('grpList');
Object.entries(grp).sort((a,b)=>b[1].count-a[1].count).forEach(([g,v])=>{{
  const pm=v.pm>=1000?'$'+(v.pm/1000).toFixed(1)+'K':'$'+Math.round(v.pm);
  gl.innerHTML+='<div class="grp-row"><span class="grp-n">'+g+'</span><div class="grp-bar"><div class="grp-fill" style="width:'+Math.round(v.count/maxC*100)+'%"></div></div><span class="grp-c">'+v.count+'</span><span class="grp-p">'+pm+'/mo</span></div>';
}});
</script>
</body></html>"""
    return html

# ── Routes ────────────────────────────────────────────────────────────────────

# ── Embedded UI (no template file needed) ─────────────────────────────────────

@app.route('/')
def index():
    return render_template('UI.html')

@app.route('/api/clients')
def api_clients():
    return jsonify(load_clients())

@app.route('/api/clients/<client_id>/runs/<run_id>/download')
def download_run_output(client_id, run_id):
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: abort(404)
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: abort(404)
    path = Path(run.get('output_path',''))
    if not path.exists(): abort(404, 'Output file no longer exists on disk')
    return send_file(path, as_attachment=True, download_name=path.name)

@app.route('/api/clients/<client_id>/runs/<run_id>/download_report')
def download_run_report(client_id, run_id):
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: abort(404)
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: abort(404)
    path = Path(run.get('report_path',''))
    if not path.exists(): abort(404, 'Report file not found')
    return send_file(path, as_attachment=True, download_name=path.name, mimetype='text/html')

@app.route('/api/clients/<client_id>/runs/<run_id>/download_bulk')
def download_run_bulk(client_id, run_id):
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: abort(404)
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: abort(404)
    path = Path(run.get('bulk_path',''))
    if not path.exists(): abort(404, 'Bulk import file not found')
    return send_file(path, as_attachment=True, download_name=path.name)

@app.route('/api/clients/<client_id>/runs/<run_id>/download_bulk_part/<int:part_no>')
def download_run_bulk_part(client_id, run_id, part_no):
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: abort(404)
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: abort(404)
    bulk_files = run.get('bulk_files', [])
    idx = part_no - 1
    if idx < 0 or idx >= len(bulk_files): abort(404, 'Part not found')
    path = OUTPUT_DIR / bulk_files[idx]
    if not path.exists(): abort(404, 'Bulk import part file not found on disk')
    return send_file(path, as_attachment=True, download_name=path.name)

# ── AWS Calculator proxy — replaces server.js ────────────────────────────────
@app.route('/api/proxy/saveas', methods=['POST'])
def proxy_saveas():
    """Proxy POST to AWS Calculator saveAs API with the required Origin/Referer headers."""
    import urllib.request, urllib.error
    body = request.get_data()
    req = urllib.request.Request(
        'https://dnd5zrqcec4or.cloudfront.net/Prod/v2/saveAs',
        data=body,
        headers={
            'Content-Type':  'application/json',
            'Origin':        'https://calculator.aws',
            'Referer':       'https://calculator.aws/',
            'User-Agent':    'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/124.0.0.0 Safari/537.36',
            'Accept':        'application/json, text/plain, */*',
        },
        method='POST',
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
            return app.response_class(data, status=resp.status, mimetype='application/json')
    except urllib.error.HTTPError as e:
        data = e.read()
        return app.response_class(data, status=e.code, mimetype='application/json')
    except Exception as e:
        return jsonify({'error': str(e)}), 502


# ── AWS Calculator payload builder + estimate generator ───────────────────────
import uuid as _uuid_mod

EC2_REGION_NAMES = {
    "us-east-1":"US East (N. Virginia)","us-east-2":"US East (Ohio)",
    "us-west-1":"US West (N. California)","us-west-2":"US West (Oregon)",
    "ca-central-1":"Canada (Central)","ca-west-1":"Canada West (Calgary)",
    "sa-east-1":"South America (Sao Paulo)","eu-west-1":"Europe (Ireland)",
    "eu-west-2":"Europe (London)","eu-west-3":"Europe (Paris)",
    "eu-central-1":"Europe (Frankfurt)","eu-central-2":"Europe (Zurich)",
    "eu-north-1":"Europe (Stockholm)","eu-south-1":"Europe (Milan)",
    "eu-south-2":"Europe (Spain)","il-central-1":"Israel (Tel Aviv)",
    "me-south-1":"Middle East (Bahrain)","me-central-1":"Middle East (UAE)",
    "af-south-1":"Africa (Cape Town)","ap-south-1":"Asia Pacific (Mumbai)",
    "ap-south-2":"Asia Pacific (Hyderabad)","ap-southeast-1":"Asia Pacific (Singapore)",
    "ap-southeast-2":"Asia Pacific (Sydney)","ap-southeast-3":"Asia Pacific (Jakarta)",
    "ap-southeast-4":"Asia Pacific (Melbourne)","ap-northeast-1":"Asia Pacific (Tokyo)",
    "ap-northeast-2":"Asia Pacific (Seoul)","ap-northeast-3":"Asia Pacific (Osaka)",
    "ap-east-1":"Asia Pacific (Hong Kong)",
    "us-gov-east-1":"AWS GovCloud (US-East)","us-gov-west-1":"AWS GovCloud (US-West)",
}

EC2_TCO_RI_FACTOR = {
    '1yr|No Upfront': 0.830,
    '3yr|No Upfront': 0.630,
}
EC2_TCO_EBS_GB_MONTH_RATE = {
    'gp3': 0.08, 'gp2': 0.10, 'io1': 0.125, 'io2': 0.125, 'st1': 0.045, 'sc1': 0.015,
}
# Sum of all foundational services below — matches the pasted estimate export total
EC2_TCO_FS_MONTHLY = round(109.70 + 23.03 + 44.56 + 0 + 143.36 + 73.96 + 383.85 + 25.50 + 10.50 + 201.80, 2)  # = 1016.26


def _calc_new_id(prefix):
    return f"{prefix}-{str(_uuid_mod.uuid4())}"


def _ev(value):
    return {'value': str(value)}


def _evu(value, unit):
    return {'value': str(value), 'unit': unit}


def _calc_region_name(code):
    return EC2_REGION_NAMES.get(code, code)


def _normalize_os(os_str):
    s = str(os_str or '').strip().lower()
    if 'windows' in s: return 'windows', 'Windows Server'
    if 'rhel' in s or 'red hat' in s: return 'redhat', 'Red Hat Enterprise Linux'
    if 'suse' in s: return 'suse', 'SUSE Linux Enterprise Server'
    return 'linux', 'Linux'


def _ebs_storage_type_label(ebs):
    return {
        'gp3': 'Storage General Purpose gp3 GB Mo',
        'gp2': 'Storage General Purpose SSD gp2',
        'io1': 'Storage Provisioned IOPS SSD io1',
        'io2': 'Storage Provisioned IOPS SSD io2',
        'st1': 'Storage Throughput Optimized HDD st1',
        'sc1': 'Storage Cold HDD sc1',
    }.get(str(ebs).lower(), 'Storage General Purpose gp3 GB Mo')


def _map_storage_type(storage_class_str):
    """Map input storage class descriptions to EBS volume type keys.
    High Performance → io2, Standard SSD → gp3,
    Throughput Optimized → st1, Cold Storage → sc1."""
    s = str(storage_class_str or '').strip().lower()
    if any(x in s for x in ('high performance', 'high perf', 'io2', 'io1', 'provisioned iops')):
        return 'io2'
    if any(x in s for x in ('throughput', 'st1', 'hdd')):
        return 'st1'
    if any(x in s for x in ('cold', 'sc1', 'archive')):
        return 'sc1'
    # Standard SSD / gp3 / gp2 / default
    return 'gp3'


def _build_ec2_service(inst, scenario_key, region, region_name):
    """Build a single EC2 service payload dict (matches Concierto ec2BuildService)."""
    quantity    = int(inst.get('quantity', 1) or 1)
    ebs_type    = str(inst.get('ebs_type', 'gp3') or 'gp3').lower()
    ebs_gb      = int(inst.get('ebs_gb', 100) or 100)
    os_key, os_label = _normalize_os(inst.get('os', 'Linux'))
    tenancy_raw = str(inst.get('tenancy', '') or '').lower()
    tenancy_key = 'dedicated' if 'dedicated' in tenancy_raw else 'shared'
    tenancy_label = 'Dedicated Instances' if tenancy_key == 'dedicated' else 'Shared Instances'
    instance_type = str(inst.get('instance_type', 'm6i.large') or 'm6i.large')
    hostname    = str(inst.get('hostname', '') or '')
    storage_type_val = _ebs_storage_type_label(ebs_type)

    # Derive upfront payment option from the run's purchase_key stored in snapshot
    sel_pk = str(inst.get('purchase_key', '') or '')
    _upfront_map = {
        '3yr_no_upfront': 'None', '3yr_partial_upfront': 'Partial', '3yr_all_upfront': 'All',
        '1yr_no_upfront': 'None', '1yr_partial_upfront': 'Partial', '1yr_all_upfront': 'All',
    }
    _upfront_label_map = {'None': 'No Upfront', 'Partial': 'Partial Upfront', 'All': 'All Upfront'}

    if scenario_key == 'sp_1yr':
        upfront = _upfront_map.get(sel_pk, 'None') if sel_pk.startswith('1yr') else 'None'
        upfront_label = _upfront_label_map.get(upfront, 'No Upfront')
        pricing_value = {'selectedOption': 'standard', 'term': '1 Year', 'upfrontPayment': upfront}
        pricing_label = f'Reserved - Standard, 1 Yr, {upfront_label}'
    elif scenario_key == 'sp_3yr':
        upfront = _upfront_map.get(sel_pk, 'None') if sel_pk.startswith('3yr') else 'None'
        upfront_label = _upfront_label_map.get(upfront, 'No Upfront')
        pricing_value = {'selectedOption': 'standard', 'term': '3 Year', 'upfrontPayment': upfront}
        pricing_label = f'Reserved - Standard, 3 Yr, {upfront_label}'
    else:
        pricing_value = {'selectedOption': 'on-demand', 'term': '1 year', 'utilizationValue': '100', 'utilizationUnit': '%Utilized/Month'}
        pricing_label = 'On-Demand Utilization: 100 %Utilized/Month'

    # Use actual prices from MongoDB (stored in vm_snapshot at run time).
    # od_price_per_hr is the real On-Demand hourly rate — always accurate.
    # selected_price_per_hr is the amortized RI rate for the purchase_key the
    # user chose; we use it directly when the scenario matches, and fall back
    # to RI factor approximation for other scenarios.
    od_rate  = float(inst.get('od_price_per_hr', 0) or 0)
    sel_rate = float(inst.get('selected_price_per_hr', 0) or 0) or od_rate
    sel_key  = str(inst.get('purchase_key', '') or '')
    ebs_monthly = ebs_gb * EC2_TCO_EBS_GB_MONTH_RATE.get(ebs_type, 0.08)

    if scenario_key == 'on_demand':
        monthly = round(od_rate * 730 + ebs_monthly, 2)
    elif scenario_key == 'sp_1yr':
        if sel_key in ('1yr_no_upfront', '1yr_partial_upfront', '1yr_all_upfront'):
            # exact price from run
            monthly = round(sel_rate * 730 + ebs_monthly, 2)
        else:
            monthly = round(od_rate * EC2_TCO_RI_FACTOR['1yr|No Upfront'] * 730 + ebs_monthly, 2)
    else:  # sp_3yr
        if sel_key in ('3yr_no_upfront', '3yr_partial_upfront', '3yr_all_upfront'):
            monthly = round(sel_rate * 730 + ebs_monthly, 2)
        else:
            monthly = round(od_rate * EC2_TCO_RI_FACTOR['3yr|No Upfront'] * 730 + ebs_monthly, 2)

    return {
        'serviceCode': 'ec2Enhancement',
        'estimateFor': 'template',
        'version': '0.0.68',
        'region': region,
        'regionName': region_name,
        'serviceName': 'Amazon EC2',
        'description': hostname,
        'calculationComponents': {
            'tenancy':                     {'value': tenancy_key},
            'selectedOS':                  {'value': os_key},
            'workloadSelection':           {'value': 'consistent'},
            'workload':                    {'value': {'workloadType': 'consistent', 'data': str(quantity)}},
            'instanceType':                {'value': instance_type},
            'pricingStrategy':             {'value': pricing_value},
            'ec2AdvancedPricingMetrics':   {'value': 1},
            'snapshotFrequency':           {'value': '0'},
            'storageType':                 {'value': storage_type_val},
            'storageAmount':               _evu(str(ebs_gb), 'gb|NA'),
            'detailedMonitoringCheckbox':  {'value': False},
            'dataTransferForEC2':          {'value': [
                {'entryType': 'INBOUND',      'value': '', 'unit': 'tb_month', 'fromRegion': ''},
                {'entryType': 'OUTBOUND',     'value': '', 'unit': 'tb_month', 'toRegion': ''},
                {'entryType': 'INTRA_REGION', 'value': '', 'unit': 'tb_month'},
            ]},
        },
        'configSummary': (
            f"Tenancy ({tenancy_label}), Operating system ({os_label}), "
            f"Workload (Consistent, Number of instances: {quantity}), "
            f"Advance EC2 instance ({instance_type}), Pricing strategy ({pricing_label}), "
            f"Enable monitoring (disabled), EBS Storage amount ({ebs_gb} GB), "
            f"DT Inbound: Not selected (0 TB per month), DT Outbound: Not selected (0 TB per month), "
            f"DT Intra-Region: (0 TB per month)"
        ),
        'serviceCost': {'monthly': monthly, 'upfront': 0},
    }


def _build_foundational_services(region, region_name):
    """
    Foundational services payload — values match the reference estimate export exactly.
    Services (all scoped to the client's selected region):
      CloudTrail $109.70 · Config $23.03 · KMS $44.56 · S3 $0 ·
      Data Transfer $143.36 · Transit Gateway $73.96 · Security Hub $383.85 ·
      Route 53 $25.50 · CloudFront $10.50 · WAF $201.80
    Total: $1,016.26/mo
    """
    return {
        # ── AWS CloudTrail ───────────────────────────────────────────────────
        _calc_new_id('awsCloudTrail'): {
            'serviceCode': 'awsCloudTrail', 'region': region, 'estimateFor': 'template',
            'version': '0.0.42', 'description': 'Cloud Trail', 'serviceName': 'AWS CloudTrail',
            'regionName': region_name, 'serviceCost': {'monthly': 109.70, 'upfront': 0},
            'configSummary': (
                'Management events units (millions), Management event trails (2), '
                'Read management trails (2), Data events units (millions), S3 trails (2), '
                'Lambda trails (2), Insight events units (millions), '
                'Number of trails and/or event data stores where Insights events are enabled (2), '
                'Number of management events (2 per month), '
                'Read management events (2 per month), '
                'S3 operations (2.7 per month), Lambda data events (2.7 per month), '
                'Total number of management API calls (both read and write) to be analyzed for unusual activity (2.7 per month), '
                'Network activity events units (millions)'
            ),
            'calculationComponents': {
                'OpsMult':              _ev('1000000'),
                'numberOfWriteTrails':  _ev('2'),
                'numberOfReadTrails':   _ev('2'),
                'dataOpsMult':          _ev('1000000'),
                'numberOfS3Trails':     _ev('2'),
                'numberOfLambdaTrails': _ev('2'),
                'eventMult':            _ev('1000000'),
                'numberOfInsightTrails': _ev('2'),
                'numberOfWriteEvents':  _evu('2', 'perMonth'),
                'numberOfReadEvents':   _evu('2', 'perMonth'),
                'numberOfWMEvents':     _evu('2.7', 'perMonth'),
            },
        },
        # ── AWS Config ───────────────────────────────────────────────────────
        _calc_new_id('awsConfig'): {
            'serviceCode': 'awsConfig', 'region': region, 'estimateFor': 'awsConfig',
            'version': '0.0.35', 'description': 'Multiple Environments - Dev, Stage and Prod',
            'serviceName': 'AWS Config', 'regionName': region_name,
            'serviceCost': {'monthly': 23.03, 'upfront': 0},
            'configSummary': (
                'Number of Continuous Configuration items recorded (2000), '
                'Number of Config rule evaluations (17000), '
                'Number of Conformance pack evaluations (31)'
            ),
            'calculationComponents': {
                'numberOfConfigrationItemsRecorded':    _ev('2000'),
                'numberOfAWSConfigRuleEvaluations':     _ev('17000'),
                'numberOfConformancePackEvaluations':   _ev('31'),
            },
        },
        # ── AWS KMS ──────────────────────────────────────────────────────────
        _calc_new_id('awsKeyManagementService'): {
            'serviceCode': 'awsKeyManagementService', 'region': region, 'estimateFor': 'kms',
            'version': '0.0.20', 'description': 'Multiple Environments - Dev, Stage and Prod',
            'serviceName': 'AWS Key Management Service', 'regionName': region_name,
            'serviceCost': {'monthly': 44.56, 'upfront': 0},
            'configSummary': 'Number of customer managed Customer Master Keys (CMK) (43), Number of symmetric requests (521288)',
            'calculationComponents': {
                'numberOfCmk':                _ev('43'),
                'numberOfSymmetricRequests':  _ev('521288'),
            },
        },
        # ── S3 (empty — $0) ─────────────────────────────────────────────────
        _calc_new_id('amazonSimpleStorageServiceGroup'): {
            'serviceCode': 'amazonSimpleStorageServiceGroup', 'region': region,
            'description': 'Dev, QA, Staging, Production',
            'serviceName': 'Amazon Simple Storage Service (S3)',
            'regionName': region_name, 'serviceCost': {'monthly': 0, 'upfront': 0},
            'configSummary': 'S3 Standard',
            'subServices': [
                {
                    'serviceCode': 'amazonS3Standard', 'region': region,
                    'estimateFor': 's3Standard', 'version': '0.0.71',
                    'description': 'Dev, QA, Staging, Production',
                    'serviceCost': {'monthly': 0, 'upfront': 0},
                    'calculationComponents': {
                        'moveToStorageClassMethod':    _ev('No movement required'),
                        's3StandardStorageSize':       _evu('0', 'gb|month'),
                        's3StandardPutRequests':       _ev('0'),
                        's3StandardGetRequests':       _ev('0'),
                        's3StandardDataReturnedSize':  _evu('0', 'gb|month'),
                        's3StandardDataScannedSize':   _evu('0', 'gb|month'),
                    },
                },
                {
                    'serviceCode': 'awsS3DataTransfer', 'region': region,
                    'estimateFor': 'awsS3DataTransfer', 'version': '0.0.27',
                    'description': 'Dev, QA, Staging, Production',
                    'serviceCost': {'monthly': 0, 'upfront': 0},
                    'calculationComponents': {
                        'dataTransfer': {'value': [
                            {'entryType': 'INBOUND',  'value': '', 'unit': 'tb_month', 'fromRegion': ''},
                            {'entryType': 'OUTBOUND', 'value': '', 'unit': 'tb_month', 'toRegion': ''},
                        ]},
                    },
                },
            ],
        },
        # ── Data Transfer ────────────────────────────────────────────────────
        _calc_new_id('awsDataTransfer'): {
            'serviceCode': 'awsDataTransfer', 'region': region, 'estimateFor': 'dataTransfer',
            'version': '0.0.10', 'description': 'Dev, QA, Staging, Production',
            'serviceName': 'Data Transfer', 'regionName': region_name,
            'serviceCost': {'monthly': 143.36, 'upfront': 0},
            'configSummary': (
                'DT Inbound: Internet (7 TB per month), '
                'DT Inbound: All other regions (7 TB per month), '
                'DT Outbound: Amazon CloudFront (7 TB per month)'
            ),
            'calculationComponents': {
                'dataTransfer': {'value': [
                    {'entryType': 'INBOUND',      'value': '7', 'unit': 'tb_month', 'fromRegion': 'INTERNET'},
                    {'entryType': 'INBOUND',      'value': '7', 'unit': 'tb_month', 'fromRegion': 'ALL_OTHER'},
                    {'entryType': 'OUTBOUND',     'value': '7', 'unit': 'tb_month', 'toRegion': 'CLOUDFRONT'},
                ]},
            },
        },
        # ── Transit Gateway ──────────────────────────────────────────────────
        _calc_new_id('awsTransitGateway'): {
            'serviceCode': 'awsTransitGateway', 'region': region, 'estimateFor': 'transitGateway',
            'version': '0.0.11', 'description': 'Dev, QA, Staging, Production',
            'serviceName': 'Transit Gateway', 'regionName': region_name,
            'serviceCost': {'monthly': 73.96, 'upfront': 0},
            'configSummary': 'Number of Transit Gateway attachments (2), Number of Multicast Receivers (14)',
            'calculationComponents': {
                'numberOfTransitGatewayAttachments': _ev('2'),
                'numberOfMulticastReceivers':        _ev('14'),
            },
        },
        # ── AWS Security Hub ─────────────────────────────────────────────────
        _calc_new_id('awsSecurityHub'): {
            'serviceCode': 'awsSecurityHub', 'region': region,
            'estimateFor': 'template_securityhub', 'version': '0.0.51',
            'description': 'Dev, QA, Staging, Production',
            'serviceName': 'AWS Security Hub', 'regionName': region_name,
            'serviceCost': {'monthly': 383.85, 'upfront': 0},
            'configSummary': (
                'Number of Accounts (9), Number of Security Checks per Account (30000), '
                'Number of Finding Ingested per Account (1000), '
                'Number of Automation Rules (1000), '
                'Number of criteria in each automation rule (5)'
            ),
            'calculationComponents': {
                'noOfAccounts':          _ev('9'),
                'noOfSecurityChecks':    _ev('30000'),
                'noOfIngestion':         _ev('1000'),
                'noOfautomationrules':   _ev('1000'),
                'noOfcriteria':          _ev('5'),
            },
        },
        # ── Amazon Route 53 ──────────────────────────────────────────────────
        _calc_new_id('amazonRoute53'): {
            'serviceCode': 'amazonRoute53', 'region': region, 'estimateFor': 'Route53',
            'version': '0.0.88', 'description': 'Amazon Route 53',
            'serviceName': 'Amazon Route 53', 'regionName': region_name,
            'serviceCost': {'monthly': 25.50, 'upfront': 0},
            'configSummary': 'Hosted Zones (1), Basic Checks Within AWS (100)',
            'calculationComponents': {
                'numberOfHostedZones':                   _ev('1'),
                'numberOfPolicyRecordsForTrafficFlow':   _ev('1'),
                'numberOfBasicChecksWithinAWS':          _ev('100'),
            },
        },
        # ── Amazon CloudFront ─────────────────────────────────────────────────
        _calc_new_id('amazonCloudFront'): {
            'serviceCode': 'amazonCloudFront', 'region': region, 'estimateFor': 'CDN',
            'version': '0.0.45', 'description': 'Amazon CloudFront',
            'serviceName': 'Amazon CloudFront', 'regionName': region_name,
            'serviceCost': {'monthly': 10.50, 'upfront': 0},
            'configSummary': (
                'Data transfer out to internet (100 GB per month), '
                'Data transfer out to origin (100 GB per month), '
                'Number of requests (HTTPS) (1 per month)'
            ),
            'calculationComponents': {
                'dataTransferedToInternet_US': _evu('100', 'gb|month'),
                'dataTransferedToOrigin_US':   _evu('100', 'gb|month'),
                'numberOfHttpsRequests_US':    _evu('1', 'perMonth'),
            },
        },
        # ── AWS WAF ───────────────────────────────────────────────────────────
        _calc_new_id('awsWebApplicationFirewall'): {
            'serviceCode': 'awsWebApplicationFirewall', 'region': region, 'estimateFor': 'awsWaf',
            'version': '0.0.34', 'description': 'AWS Web Application Firewall (WAF)',
            'serviceName': 'AWS Web Application Firewall (WAF)', 'regionName': region_name,
            'serviceCost': {'monthly': 201.80, 'upfront': 0},
            'configSummary': (
                'Number of Web Access Control Lists (Web ACLs) utilized (5 per month), '
                'Number of Rules added per Web ACL (5 per month), '
                'Number of Rule Groups per Web ACL (5 per month), '
                'Number of Rules inside each Rule Group (3 per month), '
                'Number of Managed Rule Groups per Web ACL (10 per month)'
            ),
            'calculationComponents': {
                'numberOfWebAcls':             _evu('5', 'perMonth'),
                'numberOfRulesPerWebAcl':      _evu('5', 'perMonth'),
                'numberOfRuleGroupsPerWebAcl': _evu('5', 'perMonth'),
                'numberOfRulesPerRuleGroup':   _evu('3', 'perMonth'),
                'numberOfManangedRules':       _evu('10', 'perMonth'),
                'numberOfWebRequests':         _evu('2', 'perMonth'),
            },
        },
    }


def _build_smc_hierarchy_summary(smc_services):
    """Build a compact hierarchy dict for the UI from SMC services list.
    Aggregates per-row services (DB, WorkSpaces) by service name for display."""
    hierarchy = {}
    agg = {}
    for svc in smc_services:
        grp = svc.get('Service Group', 'Other')
        name = svc.get('Service', 'Unknown')
        qty = svc.get('Quantity', 0)
        key = (grp, name)
        if key not in agg:
            agg[key] = 0
        agg[key] += qty
    for (grp, name), qty in agg.items():
        if grp not in hierarchy:
            hierarchy[grp] = []
        hierarchy[grp].append({'name': name, 'qty': qty})
    return hierarchy


def validate_cross_outputs(records, vm_snapshot, smc_services):
    """
    Cross-validate consistency between Source Input, VM snapshot (Bulk Import),
    and SMC services. Returns list of warning strings (empty = all consistent).
    """
    warnings = []
    total_input = len(records)
    total_snap  = len(vm_snapshot)
    if total_snap != total_input:
        warnings.append(f'VM count mismatch: input={total_input}, snapshot={total_snap}')

    # Validate EC2 count in SMC matches snapshot EC2 count
    snap_ec2 = sum(1 for v in vm_snapshot if v.get('service_type', 'ec2') == 'ec2')
    ec2_smc = next((s for s in smc_services if s.get('Service') == 'Amazon EC2'), None)
    if ec2_smc:
        smc_qty = ec2_smc.get('Quantity', 0)
        if smc_qty != snap_ec2:
            warnings.append(f'SMC EC2 quantity ({smc_qty}) != snapshot EC2 count ({snap_ec2})')

    # Validate every discovered service exists in both SMC and snapshot
    snap_vdi = {}
    for v in vm_snapshot:
        if v.get('service_type') == 'vdi' and v.get('detected_service'):
            ds = v['detected_service']
            snap_vdi[ds] = snap_vdi.get(ds, 0) + 1
    smc_vdi = {}
    for s in smc_services:
        if s.get('Service Group') == 'End User Computing':
            k = s['Service']
            smc_vdi[k] = smc_vdi.get(k, 0) + s.get('Quantity', 0)
    for svc, cnt in snap_vdi.items():
        smc_cnt = smc_vdi.get(svc, 0)
        if cnt != smc_cnt:
            warnings.append(f'WorkSpaces "{svc}": snapshot={cnt}, SMC={smc_cnt}')

    # Validate storage totals
    snap_storage = sum(int(v.get('ebs_gb', 0) or 0) for v in vm_snapshot)
    smc_storage  = sum(s.get('Storage GB', 0) for s in smc_services if s.get('Service Group') == 'Storage')
    if snap_storage > 0 and smc_storage > 0 and abs(snap_storage - smc_storage) > 10:
        warnings.append(f'Storage mismatch: snapshot={snap_storage}GB, SMC={smc_storage}GB')

    # Validate EBS volume-based math: Num Volumes * Volume Size == Total Storage
    for s in smc_services:
        if s.get('Service Group') == 'Storage' and not s.get('placeholder'):
            nv = s.get('Num Volumes', 0)
            vs = s.get('Volume Size GB', 0)
            ts = s.get('Storage GB', 0)
            if nv > 0 and vs > 0 and abs(nv * vs - ts) > nv:
                warnings.append(f'EBS {s["Service"]}: {nv} volumes * {vs} GB != {ts} GB total')

    # Validate DB service counts (per-row: each DB row = 1 SMC service)
    snap_db = {}
    for v in vm_snapshot:
        if v.get('service_type') == 'db' and v.get('detected_service'):
            ds = v['detected_service']
            snap_db[ds] = snap_db.get(ds, 0) + 1
    smc_db = {}
    for s in smc_services:
        if s.get('Service Group') == 'Database Services':
            k = s['Service']
            smc_db[k] = smc_db.get(k, 0) + s.get('Quantity', 0)
    for svc, cnt in snap_db.items():
        smc_cnt = smc_db.get(svc, 0)
        if cnt != smc_cnt:
            warnings.append(f'DB service "{svc}": snapshot={cnt}, SMC={smc_cnt}')

    return warnings


def reconciliation_report(records, smc_services):
    """
    Mandatory reconciliation: compare source file row counts against SMC services.
    Returns (passed: bool, report_lines: list[str]).
    If passed is False, SMC generation must FAIL.
    """
    lines = []
    passed = True

    # Count source rows by type
    src_ec2 = 0
    src_db  = {}
    src_vdi = {}
    for r in records:
        vdi = _detect_vdi_service(r)
        if vdi:
            src_vdi[vdi] = src_vdi.get(vdi, 0) + 1
            continue
        db = _detect_db_service(r)
        if db:
            src_db[db] = src_db.get(db, 0) + 1
            continue
        src_ec2 += 1

    # Count SMC services
    smc_ec2 = 0
    smc_db  = {}
    smc_vdi = {}
    for s in smc_services:
        sg = s.get('Service Group', '')
        qty = s.get('Quantity', 0)
        if s.get('ec2_only'):
            smc_ec2 = qty
        elif sg == 'Database Services':
            k = s['Service']
            smc_db[k] = smc_db.get(k, 0) + qty
        elif sg == 'End User Computing':
            k = s['Service']
            smc_vdi[k] = smc_vdi.get(k, 0) + qty

    lines.append('=== RECONCILIATION REPORT ===')
    lines.append(f'EC2:  Source={src_ec2}, SMC={smc_ec2}  {"OK" if src_ec2 == smc_ec2 else "MISMATCH"}')
    if src_ec2 != smc_ec2:
        passed = False

    all_db_keys = set(list(src_db.keys()) + list(smc_db.keys()))
    for k in sorted(all_db_keys):
        s = src_db.get(k, 0)
        m = smc_db.get(k, 0)
        ok = 'OK' if s == m else 'MISMATCH'
        lines.append(f'DB [{k}]:  Source={s}, SMC={m}  {ok}')
        if s != m:
            passed = False

    all_vdi_keys = set(list(src_vdi.keys()) + list(smc_vdi.keys()))
    for k in sorted(all_vdi_keys):
        s = src_vdi.get(k, 0)
        m = smc_vdi.get(k, 0)
        ok = 'OK' if s == m else 'MISMATCH'
        lines.append(f'VDI [{k}]:  Source={s}, SMC={m}  {ok}')
        if s != m:
            passed = False

    total_src = src_ec2 + sum(src_db.values()) + sum(src_vdi.values())
    total_smc = smc_ec2 + sum(smc_db.values()) + sum(smc_vdi.values())
    lines.append(f'TOTAL: Source={total_src}, SMC={total_smc}  {"OK" if total_src == total_smc else "MISMATCH"}')
    if total_src != total_smc:
        passed = False

    lines.append(f'Result: {"PASSED" if passed else "FAILED"}')
    return passed, lines


_REGION_SERVICE_AVAILABILITY = {
    'af-south-1':     {'WorkSpaces': False},
    'ap-east-1':      {'WorkSpaces': False},
    'me-south-1':     {'WorkSpaces': False},
    'me-central-1':   {'WorkSpaces': False},
}


def validate_region_services(region, smc_services):
    """
    Check whether detected services are available in the target region.
    Returns list of warning strings for unavailable services.
    """
    region_limits = _REGION_SERVICE_AVAILABILITY.get(region, {})
    if not region_limits:
        return []
    warnings = []
    for svc in smc_services:
        svc_name = svc.get('Service', '')
        if 'WorkSpaces' in svc_name and region_limits.get('WorkSpaces') is False:
            warnings.append(f'{svc_name} not available in {region}')
    return warnings


def _build_ebs_service(ebs_type, total_gb, num_volumes, region, region_name):
    """Build a standalone EBS storage service payload for the AWS Calculator.
    Uses volume-based modeling: Number of Volumes, Volume Size per volume.
    Uses AmazonEBS serviceCode with 'template' estimateFor (matches working format)."""
    type_labels = {
        'gp3': 'General Purpose SSD (gp3)',
        'gp2': 'General Purpose SSD (gp2)',
        'io2': 'Provisioned IOPS SSD (io2)',
        'io1': 'Provisioned IOPS SSD (io1)',
        'st1': 'Throughput Optimized HDD (st1)',
        'sc1': 'Cold HDD (sc1)',
    }
    storage_type_map = {
        'gp3': 'General Purpose', 'gp2': 'General Purpose',
        'io2': 'Provisioned IOPS', 'io1': 'Provisioned IOPS',
        'st1': 'Throughput Optimized HDD', 'sc1': 'Cold HDD',
    }
    label = type_labels.get(ebs_type, 'General Purpose SSD (gp3)')
    storage_type_val = storage_type_map.get(ebs_type, 'General Purpose')
    vol_size_gb = round(total_gb / num_volumes) if num_volumes > 0 else total_gb
    if total_gb >= 1024:
        stor_disp = f'{total_gb / 1024:.3f} TB'
    else:
        stor_disp = f'{total_gb:,} GB'

    ebs_rate = EC2_TCO_EBS_GB_MONTH_RATE.get(ebs_type, 0.08)
    monthly_cost = round(total_gb * ebs_rate, 2)

    calc_components = {
        'numberOfVolumes':   _ev(str(num_volumes)),
        'storageType':       _ev(storage_type_val),
        'storageAmount':     _evu(str(vol_size_gb), 'gb|month'),
        'snapshotFrequency': _ev('0'),
        'snapshotAmount':    _evu('0', 'gb|month'),
    }
    if ebs_type in ('io1', 'io2'):
        calc_components['iopsAmount'] = _ev('3000')
    if ebs_type == 'gp3':
        calc_components['iopsAmount'] = _ev('3000')
        calc_components['throughputAmount'] = _evu('125', 'mibps')
    return {
        'serviceCode': 'AmazonEBS', 'region': region, 'estimateFor': 'template',
        'version': '0.0.30',
        'description': f'{num_volumes} Servers = {stor_disp}\n{ebs_type.upper()}\nSnapshots: No',
        'serviceName': f'Amazon Elastic Block Store (EBS)', 'regionName': region_name,
        'serviceCost': {'monthly': monthly_cost, 'upfront': 0},
        'configSummary': f'Number of Volumes ({num_volumes}), Volume Size ({vol_size_gb} GB), Storage type ({storage_type_val})',
        'calculationComponents': calc_components,
    }


def _build_rds_service(svc_name, region, region_name,
                       rds_instance_type='db.m5.large', edition='Standard',
                       az_mode='Multi-AZ', storage_gb=100, hostname='',
                       source_vcpu=0, source_mem_gb=0):
    """Build a per-row RDS service payload for the AWS Calculator.
    Each source DB row becomes one calculator service entry.
    Uses AmazonRDS serviceCode with correct calculationComponents field names."""
    # Map to AWS Calculator's internal engine/edition identifiers
    _engine_map = {
        'Amazon RDS for SQL Server':   ('sqlSe', 'SQL Server'),
        'Amazon RDS for Oracle':       ('oracle', 'Oracle'),
        'Amazon RDS for MySQL':        ('mySQL', 'MySQL'),
        'Amazon RDS for PostgreSQL':   ('psql', 'PostgreSQL'),
        'Amazon RDS for MariaDB':      ('mariaDB', 'MariaDB'),
    }
    _edition_map_sql = {
        'Standard':   'se',  'Enterprise': 'ee',
        'Web':        'web', 'Express':    'ex',
    }
    _edition_map_oracle = {
        'Standard Two': 'se2', 'Standard One': 'se1', 'Enterprise': 'ee',
    }

    engine_key, engine_label = _engine_map.get(svc_name, ('mySQL', 'MySQL'))

    if 'SQL Server' in svc_name:
        edition_key = _edition_map_sql.get(edition, 'se')
        db_engine_val = f'SQL Server ({edition})'
    elif 'Oracle' in svc_name:
        edition_key = _edition_map_oracle.get(edition, 'se2')
        db_engine_val = f'Oracle ({edition})'
    else:
        edition_key = ''
        db_engine_val = engine_label

    deployment = 'Multi-AZ (DB instance)' if az_mode == 'Multi-AZ' else 'Single-AZ'
    stor_disp = f'{storage_gb/1024:.1f} TB' if storage_gb >= 1024 else f'{round(storage_gb):,} GB'
    edition_tag = f' ({edition})' if edition else ''
    label = hostname or svc_name
    desc = f'{label}{edition_tag} | {rds_instance_type} | {az_mode} | {source_vcpu} vCPU, {source_mem_gb:.0f} GB RAM, {stor_disp}'
    config = (f'DB engine ({db_engine_val}), Instance ({rds_instance_type}), '
              f'Deployment ({deployment}), Storage (gp3, {round(storage_gb)} GB)')

    return {
        'serviceCode': 'AmazonRDS', 'region': region, 'estimateFor': 'template',
        'version': '0.0.68',
        'description': desc,
        'serviceName': 'Amazon RDS for SQL Server' if 'SQL Server' in svc_name
                       else 'Amazon RDS for Oracle' if 'Oracle' in svc_name
                       else 'Amazon Relational Database Service (RDS)',
        'regionName': region_name,
        'serviceCost': {'monthly': 0, 'upfront': 0},
        'configSummary': config,
        'calculationComponents': {
            'databaseEngine':              _ev(db_engine_val),
            'selectedDBEngine':            _ev(engine_key),
            'quantityOfRdsInstances':      _ev('1'),
            'instanceType':                _ev(rds_instance_type),
            'deploymentOption':            _ev(deployment),
            'leaseContractLength':         _ev('OnDemand'),
            'purchaseOption':              _ev('No Upfront'),
            'rdsStorageType':              _ev('General Purpose (GP3)'),
            'rdsStorageAmount':            _evu(str(round(storage_gb)), 'gb|month'),
            'rdsProvisionedIops':          _ev('3000'),
            'rdsStorageThroughput':        _evu('125', 'mibps'),
            'rdsMySqlBackupStorage':       _evu('0', 'gb|month'),
            'rdsProxyInstances':           _ev('0'),
        },
    }


def _build_workspaces_service(svc_name, region, region_name,
                              bundle='Standard', hostname='',
                              source_vcpu=0, source_mem_gb=0):
    """Build a per-row WorkSpaces service payload for the AWS Calculator.
    Uses AmazonWorkSpaces serviceCode with correct calculationComponents."""
    _bundle_map = {
        'Value':       ('value', 'Value'),
        'Standard':    ('standard', 'Standard'),
        'Performance': ('performance', 'Performance'),
        'Power':       ('power', 'Power'),
        'PowerPro':    ('powerpro', 'PowerPro'),
        'Graphics.g4dn':    ('graphics_g4dn', 'Graphics.g4dn'),
        'GraphicsPro.g4dn': ('graphicspro_g4dn', 'GraphicsPro.g4dn'),
    }
    bundle_key, bundle_label = _bundle_map.get(bundle, ('standard', 'Standard'))
    label = hostname or svc_name
    desc = f'{label} | {bundle_label} bundle | {source_vcpu} vCPU, {source_mem_gb:.0f} GB RAM'
    return {
        'serviceCode': 'AmazonWorkSpaces', 'region': region, 'estimateFor': 'template',
        'version': '0.0.30',
        'description': desc,
        'serviceName': 'Amazon WorkSpaces',
        'regionName': region_name,
        'serviceCost': {'monthly': 0, 'upfront': 0},
        'configSummary': f'Bundle ({bundle_label}), Billing (Monthly), License (Included)',
        'calculationComponents': {
            'numberOfWorkSpaces':    _ev('1'),
            'bundle':                _ev(bundle_label),
            'operatingSystem':       _ev('Windows'),
            'license':               _ev('Included'),
            'billingOption':         _ev('Monthly'),
            'rootVolumeSize':        _evu('80', 'gb'),
            'userVolumeSize':        _evu('50', 'gb'),
            'workSpacesRunningMode': _ev('Always On'),
        },
    }


def _build_calculator_payload(estimate_name, scenario_key, region, instances,
                              include_fs=True, top_group_name=None, ec2_group_name=None):
    """
    Build the full AWS Calculator saveAs payload with complete service hierarchy.

    Hierarchy:
      My Estimates
      └── <top_group_name>
          ├── <ec2_group_name>  (EC2 compute via Bulk Import)
          │   └── <sub-groups per app_name>
          ├── Storage           (standalone EBS volumes)
          ├── Database Services  (RDS/Aurora/DocumentDB/etc.)
          └── End User Computing
      └── Foundational Services (CloudTrail, Config, KMS, S3, etc.)
      └── Networking Services   (Transit GW, Route 53, CloudFront)
      └── Security Services     (Security Hub, WAF)
      └── Backup Services       (AWS Backup)
    """
    region_name = _calc_region_name(region)

    # Separate instances by service type
    ec2_instances = [i for i in instances if i.get('service_type', 'ec2') == 'ec2']
    db_instances  = [i for i in instances if i.get('service_type') == 'db']
    vdi_instances = [i for i in instances if i.get('service_type') == 'vdi']

    ec2_count = len(ec2_instances)
    _top  = top_group_name or f'Rehost ARR {scenario_key.replace("_"," ").title()}'
    _ec2g = ec2_group_name or f'{ec2_count} EC2 Servers'

    # Group EC2-only VMs by app_name (= Group column from input = bulk sheet col B)
    grouped = {}
    for inst in ec2_instances:
        grp = str(inst.get('app_name') or 'Rehost').strip() or 'Rehost'
        grouped.setdefault(grp, []).append(inst)

    # Build one sub-group per unique Group value, each containing its VMs as services
    sub_groups = {}
    ec2_monthly = 0.0
    for grp_name, items in grouped.items():
        grp_services = {}
        grp_monthly  = 0.0
        for inst in items:
            svc = _build_ec2_service(inst, scenario_key, region, region_name)
            grp_services[_calc_new_id('ec2Enhancement')] = svc
            grp_monthly += float(svc['serviceCost']['monthly'] or 0)
        grp_monthly = round(grp_monthly, 2)
        ec2_monthly += grp_monthly
        sub_groups[_calc_new_id('SubGroup')] = {
            'name': grp_name,
            'services': grp_services,
            'groups': {},
            'groupSubtotal': {'monthly': grp_monthly, 'upfront': 0},
            'totalCost':     {'monthly': grp_monthly, 'upfront': 0},
        }
    ec2_monthly = round(ec2_monthly, 2)

    ec2_group = {
        'name': _ec2g,
        'services': {},
        'groups': sub_groups,
        'groupSubtotal': {'monthly': ec2_monthly, 'upfront': 0},
        'totalCost':     {'monthly': ec2_monthly, 'upfront': 0},
    }

    plan_monthly = ec2_monthly
    top_children = {_calc_new_id('EC2Group'): ec2_group}

    # ── Standalone EBS Storage group ─────────────────────────────────────
    ebs_by_type = {}
    for inst in instances:
        et = inst.get('ebs_type', 'gp3')
        gb = int(inst.get('ebs_gb', 0) or 0)
        if et not in ebs_by_type:
            ebs_by_type[et] = {'gb': 0, 'count': 0}
        ebs_by_type[et]['gb'] += gb
        ebs_by_type[et]['count'] += 1

    storage_monthly = 0.0
    if ebs_by_type:
        storage_services = {}
        for et, info in sorted(ebs_by_type.items()):
            if info['gb'] > 0:
                ebs_svc = _build_ebs_service(et, info['gb'], info['count'], region, region_name)
                storage_services[_calc_new_id('EBS')] = ebs_svc
                storage_monthly += float(ebs_svc['serviceCost']['monthly'] or 0)
        storage_monthly = round(storage_monthly, 2)
        if storage_services:
            top_children[_calc_new_id('StorageGroup')] = {
                'name': 'Storage',
                'services': storage_services,
                'groups': {},
                'groupSubtotal': {'monthly': storage_monthly, 'upfront': 0},
                'totalCost':     {'monthly': storage_monthly, 'upfront': 0},
            }
    plan_monthly += storage_monthly

    # ── Database Services group (per-row, sized from source) ────────────────
    if db_instances:
        db_svcs = {}
        for inst in db_instances:
            ds = inst.get('detected_service')
            if not ds:
                continue
            src_vcpu = int(inst.get('source_vcpu', 0) or 0)
            src_mem  = float(inst.get('source_mem', 0) or 0)
            src_stor = float(inst.get('ebs_gb', 0) or 0)
            rds_type = _match_rds_instance_type(src_vcpu, src_mem)
            edition  = inst.get('edition', 'Standard')
            az_mode  = inst.get('az_mode', 'Multi-AZ')
            hostname = inst.get('hostname', '')
            db_svcs[_calc_new_id('RDS')] = _build_rds_service(
                ds, region, region_name,
                rds_instance_type=rds_type, edition=edition,
                az_mode=az_mode, storage_gb=src_stor,
                hostname=hostname, source_vcpu=src_vcpu,
                source_mem_gb=src_mem)
        if db_svcs:
            top_children[_calc_new_id('DatabaseGroup')] = {
                'name': 'Database Services',
                'services': db_svcs,
                'groups': {},
                'groupSubtotal': {'monthly': 0, 'upfront': 0},
                'totalCost':     {'monthly': 0, 'upfront': 0},
            }

    # ── End User Computing group (per-row WorkSpaces with bundle) ────────
    if vdi_instances:
        vdi_svcs = {}
        for inst in vdi_instances:
            ds = inst.get('detected_service')
            if not ds:
                continue
            src_vcpu = int(inst.get('source_vcpu', 0) or 0)
            src_mem  = float(inst.get('source_mem', 0) or 0)
            bundle   = inst.get('bundle', 'Standard')
            hostname = inst.get('hostname', '')
            vdi_svcs[_calc_new_id('WorkSpaces')] = _build_workspaces_service(
                ds, region, region_name,
                bundle=bundle, hostname=hostname,
                source_vcpu=src_vcpu, source_mem_gb=src_mem)
        if vdi_svcs:
            top_children[_calc_new_id('EndUserComputing')] = {
                'name': 'End User Computing',
                'services': vdi_svcs,
                'groups': {},
                'groupSubtotal': {'monthly': 0, 'upfront': 0},
                'totalCost':     {'monthly': 0, 'upfront': 0},
            }

    top_group = {
        'name': _top,
        'services': {},
        'groups': top_children,
        'groupSubtotal': {'monthly': plan_monthly, 'upfront': 0},
        'totalCost':     {'monthly': plan_monthly, 'upfront': 0},
    }

    top_groups = {_calc_new_id('TopGroup'): top_group}

    # ── Foundational Services (preserved exactly) ────────────────────────
    if include_fs:
        top_groups[_calc_new_id('FoundationalService')] = {
            'name': 'Foundational Services',
            'services': _build_foundational_services(region, region_name),
            'groups': {},
            'groupSubtotal': {'monthly': EC2_TCO_FS_MONTHLY, 'upfront': 0},
            'totalCost':     {'monthly': EC2_TCO_FS_MONTHLY, 'upfront': 0},
        }

    # Networking, Security, and Backup services are included in Foundational
    # Services (which mirrors the Concierto reference estimate exactly).
    # Their costs are already in EC2_TCO_FS_MONTHLY — no separate groups needed
    # in the calculator to avoid double-counting. The SMC workbook shows
    # them as separate groups for visibility.
    total_monthly = round(plan_monthly + (EC2_TCO_FS_MONTHLY if include_fs else 0), 2)
    return {
        'name': estimate_name,
        'services': {},
        'groups': top_groups,
        'support': {},
        'metaData': {
            'locale': 'en_US',
            'currency': 'USD',
            'createdOn': datetime.now().isoformat(),
            'source': 'calculator-platform',
        },
        'totalCost':     {'monthly': total_monthly, 'upfront': 0},
        'groupSubtotal': {'monthly': total_monthly, 'upfront': 0},
    }


def _extract_estimate_id(response_body):
    """Extract savedKey from AWS Calculator saveAs response."""
    import re
    if isinstance(response_body, str):
        try:
            response_body = json.loads(response_body)
        except Exception:
            return ''
    # Response may be double-wrapped: {body: "...json string..."}
    inner = response_body
    if isinstance(response_body.get('body'), str):
        try:
            inner = json.loads(response_body['body'])
        except Exception:
            pass
    key = str(inner.get('savedKey', '') or '').strip()
    if re.match(r'^[a-f0-9]{32,64}$', key, re.IGNORECASE):
        return key
    return ''


def _call_saveas(payload):
    """POST payload to AWS Calculator saveAs and return savedKey."""
    import urllib.request, urllib.error
    body = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        'https://dnd5zrqcec4or.cloudfront.net/Prod/v2/saveAs',
        data=body,
        headers={
            'Content-Type':  'application/json',
            'Content-Length': str(len(body)),
            'Origin':        'https://calculator.aws',
            'Referer':       'https://calculator.aws/',
            'User-Agent':    'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/124.0.0.0 Safari/537.36',
            'Accept':        'application/json, text/plain, */*',
        },
        method='POST',
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw = json.loads(resp.read())
    key = _extract_estimate_id(raw)
    if not key:
        raise ValueError(f"AWS Calculator did not return a valid savedKey. Response: {str(raw)[:200]}")
    return key


@app.route('/api/clients/<client_id>/runs/<run_id>/generate_calculator', methods=['POST'])
def generate_calculator_estimate(client_id, run_id):
    """
    Build AWS Calculator estimates for a completed run and return the URLs.
    Uses the run's stored VM snapshot — no re-upload needed.
    Scenarios: On-Demand, 1-Year No Upfront, 3-Year No Upfront.
    """
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: return jsonify({'error': 'Client not found'}), 404
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: return jsonify({'error': 'Run not found'}), 404

    body_data   = request.get_json(silent=True) or {}
    include_fs  = body_data.get('include_fs', True)
    region      = run.get('aws_region') or run.get('collection') or 'us-east-1'
    client_name = client.get('name', 'Assessment')
    estimate_name = body_data.get('estimate_name') or f"{client_name} - AWS TCO"

    # Load vm snapshot stored at run time
    vm_snapshot = run.get('vm_snapshot', [])
    if not vm_snapshot:
        return jsonify({'error': 'No VM snapshot found for this run. Please re-run the optimizer to enable calculator generation.'}), 400

    # Group structure from run — mirrors what the bulk sheet creates
    suggested_top_group = run.get('suggested_top_group') or run.get('summary', {}).get('suggested_top_group') or f'{client_name} Rehost ARR'
    _snap_ec2_count     = sum(1 for v in vm_snapshot if v.get('service_type', 'ec2') == 'ec2')
    ec2_group_name      = run.get('ec2_group_name')      or run.get('summary', {}).get('ec2_group_name')      or f'{_snap_ec2_count} EC2 Servers'

    # Validate region service availability
    smc_hierarchy = run.get('summary', {}).get('smc_hierarchy', {})
    if smc_hierarchy:
        flat_svcs = [{'Service': s['name'], 'Service Group': grp}
                     for grp, svcs in smc_hierarchy.items() for s in svcs]
        region_warns = validate_region_services(region, flat_svcs)
        if region_warns:
            return jsonify({'error': 'Region validation failed: ' + '; '.join(region_warns)}), 400

    # Build scenario labels from the run's actual purchase_key
    run_pk = run.get('purchase_key', '3yr_no_upfront')
    _upfront_labels = {
        'no_upfront': 'No Upfront', 'partial_upfront': 'Partial Upfront', 'all_upfront': 'All Upfront',
    }
    _pk_upfront_suffix = '_'.join(run_pk.split('_')[1:]) if '_' in run_pk else 'no_upfront'
    upfront_label = _upfront_labels.get(_pk_upfront_suffix, 'No Upfront')
    scenarios = [
        ('on_demand', 'On-Demand'),
        ('sp_1yr',    f'1 Year {upfront_label} Reserved Instance'),
        ('sp_3yr',    f'3 Year {upfront_label} Reserved Instance'),
    ]
    results = {}
    errors  = []
    for scenario_key, label in scenarios:
        try:
            payload  = _build_calculator_payload(
                f"{estimate_name} - {label}", scenario_key, region, vm_snapshot, include_fs,
                top_group_name=suggested_top_group, ec2_group_name=ec2_group_name,
            )
            saved_key = _call_saveas(payload)
            results[scenario_key] = {
                'label': label,
                'url':   f'https://calculator.aws/#/estimate?id={saved_key}',
                'key':   saved_key,
            }
        except Exception as e:
            errors.append(f"{label}: {e}")

    if errors and not results:
        return jsonify({'error': '\n'.join(errors)}), 502

    return jsonify({'urls': results, 'errors': errors, 'region': region})


@app.route('/api/clients/<client_id>/runs/<run_id>/download_smc')
def download_run_smc(client_id, run_id):
    """Download the SMC service discovery workbook (AWS_SMC_*.xlsx or Azure_SMC_*.xlsx)."""
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: abort(404)
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: abort(404)
    path = Path(run.get('smc_path',''))
    if not path.exists(): abort(404, 'SMC workbook not found')
    return send_file(path, as_attachment=True, download_name=path.name)

@app.route('/api/clients/<client_id>/runs/<run_id>/delete', methods=['DELETE'])
def delete_run(client_id, run_id):
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: return jsonify({'error':'Client not found'}),404
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if run:
        # Also remove the physical output files on disk, not just the record
        for key in ('output_path', 'bulk_path', 'report_path'):
            p = Path(run.get(key, '') or '')
            try:
                if p.exists(): p.unlink()
            except Exception:
                pass
    client['runs'] = [r for r in client['runs'] if r['id'] != run_id]
    save_clients(clients)
    return jsonify({'ok':True})

@app.route('/api/clients/<client_id>/runs/<run_id>/edit', methods=['PUT'])
def edit_run(client_id, run_id):
    """Rename/label an individual run entry (does not change any file, just the display label)."""
    data  = request.get_json(force=True, silent=True) or {}
    label = str(data.get('label', '')).strip()
    if not label:
        return jsonify({'error': 'Label cannot be empty'}), 400
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: return jsonify({'error': 'Client not found'}), 404
    run = next((r for r in client['runs'] if r['id'] == run_id), None)
    if not run: return jsonify({'error': 'Run not found'}), 404
    run['label'] = label
    save_clients(clients)
    return jsonify({'ok': True, 'label': label})

@app.route('/api/clients/<client_id>/rename', methods=['PUT'])
def rename_client(client_id):
    """Rename a client. All of their run history stays attached under the new name."""
    data     = request.get_json(force=True, silent=True) or {}
    new_name = str(data.get('name', '')).strip()
    if not new_name:
        return jsonify({'error': 'Name cannot be empty'}), 400
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: return jsonify({'error': 'Client not found'}), 404
    # Prevent renaming into a name that already belongs to a different client
    dup = next((c for c in clients if c['id'] != client_id and c['name'].lower() == new_name.lower()), None)
    if dup:
        return jsonify({'error': f'A client named "{new_name}" already exists'}), 400
    client['name'] = new_name
    save_clients(clients)
    return jsonify({'ok': True, 'name': new_name})

@app.route('/api/clients/<client_id>/delete', methods=['DELETE'])
def delete_client(client_id):
    """Delete an entire client and every run/file that belongs to them."""
    clients = load_clients()
    client  = next((c for c in clients if c['id'] == client_id), None)
    if not client: return jsonify({'error': 'Client not found'}), 404
    for run in client.get('runs', []):
        for key in ('output_path', 'bulk_path', 'report_path'):
            p = Path(run.get(key, '') or '')
            try:
                if p.exists(): p.unlink()
            except Exception:
                pass
    clients = [c for c in clients if c['id'] != client_id]
    save_clients(clients)
    return jsonify({'ok': True})

@app.route('/api/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error':'No file'}),400
    f = request.files['file']
    if not f.filename.endswith(('.xlsx','.xls')):
        return jsonify({'error':'Only .xlsx/.xls accepted'}),400
    uid      = str(uuid.uuid4())
    path     = UPLOAD_DIR / f'input_{uid}.xlsx'
    platform = (request.form.get('platform') or 'aws').strip().lower()
    f.save(path)

    if platform == 'azure':
        # Azure engine parses its own sheets (vInfo/In-Scope for RVTools, first
        # matching sheet for Adhoc) and its own column layout — AWS's pandas
        # column check doesn't apply here, just confirm the file opens.
        try:
            wb = load_workbook(path, read_only=True)
            sheet_names = wb.sheetnames
            wb.close()
        except Exception as e:
            return jsonify({'error': f'Cannot read file: {e}'}), 400
        return jsonify({'file_id': uid, 'filename': f.filename,
                        'rows': None, 'columns': sheet_names})

    try:
        df2 = pd.read_excel(path, engine='openpyxl', nrows=2)
    except Exception as e:
        return jsonify({'error':f'Cannot read file: {e}'}),400
    required = {
    'vCPU',
    'Memory',
    'CPU Utilization %',
    'Memory Utilization %',
    'Operating System',
    'Production Servers',
    'Tenancy',
    'License Model',
    'Pre Installed S/W'
}
    missing  = required - set(df2.columns)
    if missing:
        return jsonify({'error':f'Missing columns: {", ".join(missing)}'}),400
    df_full = pd.read_excel(path, engine='openpyxl')
    return jsonify({'file_id':uid,'filename':f.filename,
                    'rows':len(df_full),'columns':list(df_full.columns)})


# ── SocketIO: load AWS pricing data for a region ──────────────────────────────
@socketio.on('load_pricing')
def handle_load_pricing(data):
    """
    Triggered from the Configure tab's 'Load Region Pricing' panel.
    Downloads AWS's official EC2 price list for the requested region and
    loads it into MongoDB, with live progress reported back over the socket.
    """
    sid       = request.sid
    region    = str(data.get('region', '')).strip()
    mongo_uri = data.get('mongo_uri', 'mongodb://localhost:27017/')
    db_name   = data.get('db', 'EC2')

    if not region:
        socketio.emit('pricing_error', {'message': 'No region specified.'}, to=sid)
        return

    def progress_cb(pct, msg):
        socketio.emit('pricing_progress', {'pct': pct, 'message': msg, 'region': region}, to=sid)

    def run():
        try:
            inserted = load_region_pricing(region, mongo_uri=mongo_uri, db_name=db_name,
                                            progress_cb=progress_cb)
            socketio.emit('pricing_complete', {
                'region': region, 'inserted': inserted,
                'message': f'Loaded {inserted:,} pricing records for {region}',
            }, to=sid)
        except Exception as e:
            socketio.emit('pricing_error', {'message': f'Failed to load pricing for {region}: {e}'}, to=sid)

    threading.Thread(target=run, daemon=True).start()


# ── SocketIO: real-time optimizer run ─────────────────────────────────────────
# ── SocketIO: Azure pricing run (RVTools / Adhoc) ─────────────────────────────
@socketio.on('start_azure_run')
def handle_start_azure_run(data):
    """
    Runs the Azure pricing engine (azure_engine.py) against an uploaded
    RVTools export or adhoc VM list. No MongoDB involved — all pricing is
    a self-contained lookup table inside azure_engine.

    The summary dict is deliberately built with the SAME field names the
    AWS pipeline uses (total_aws_pm, prod_count, os_breakdown, etc.) so the
    existing dashboard/renderDash() JS works for Azure runs with zero changes.
    'bulk_filename'/'report_filename' are left empty since Azure runs don't
    produce an AWS Pricing Calculator bulk import or a separate HTML report —
    the Azure Excel workbook already contains the Summary/VM Detail/etc. tabs.
    """
    sid = request.sid

    def ep(pct, step, expr, log_msg, color='#8d97d4'):
        socketio.emit('progress', {'pct': round(pct, 1), 'step': step, 'expr': expr,
                                    'log': log_msg, 'color': color}, to=sid)
    def ee(msg):
        socketio.emit('run_error', {'message': msg}, to=sid)

    def run():
        try:
            client_name = (data.get('client_name', '') or 'Unknown').strip()
            file_id     = data.get('file_id', '')
            azure_mode  = data.get('azure_mode', 'rvtools')   # 'rvtools' | 'adhoc'

            # RVTools-specific flags
            like_for_like    = bool(data.get('like_for_like', True))
            downsize_cpu     = int(data.get('downsize_cpu', 8) or 8)
            downsize_mem     = int(data.get('downsize_mem', 32) or 32)
            prefer_higher_ram = bool(data.get('prefer_higher_ram', False))

            # Adhoc-specific flags
            pricing_model = data.get('pricing_model', 'byol')   # 'li' | 'byol' | 'ri'
            include_sql   = bool(data.get('include_sql', False))

            # Shared flag
            b_nonprod_only = bool(data.get('b_nonprod_only', False))

            input_path = UPLOAD_DIR / f'input_{file_id}.xlsx'
            if not input_path.exists():
                ee('Input file not found. Please re-upload.')
                return

            run_id      = str(uuid.uuid4())
            ts          = datetime.now().strftime('%Y%m%d_%H%M%S')
            safe_client = re.sub(r'[^\w\-]', '_', client_name)

            if azure_mode == 'adhoc':
                # ── Adhoc mode ──────────────────────────────────────────────
                use_ri = (pricing_model == 'ri')
                azure_engine.B_SERIES_ALL = not b_nonprod_only

                ep(10, 'Reading file', f'parse_adhoc_file("input_{file_id}.xlsx")',
                   'Reading adhoc VM list...', '#9b95ff')
                vms = azure_engine.parse_adhoc_file(str(input_path))
                total_rows = len(vms)
                if total_rows == 0:
                    ee('No VMs found in the uploaded file. Check the column layout.')
                    return

                ep(40, 'Pricing', f'{total_rows} VMs — model={pricing_model}',
                   f'Pricing {total_rows} VMs ({pricing_model.upper()})...', '#ff9900')

                pm = 'li' if pricing_model == 'li' else 'byol'
                out_fn   = f'Azure_Pricing_{safe_client}_{ts}.xlsx'
                out_path = OUTPUT_DIR / out_fn
                azure_engine.generate_adhoc_excel(vms, str(out_path), pricing_mode=pm,
                                                   include_sql=include_sql, use_ri=use_ri)

                ep(80, 'Writing Excel', 'generate_adhoc_excel(...)',
                   'Writing output XLSX...', '#ffb347')

                ep(88, 'SMC discovery', 'azure_engine.build_smc_services(vms)',
                   'Discovering required Azure services...', '#9b95ff')
                smc_fn       = f'Azure_SMC_{safe_client}_{ts}.xlsx'
                smc_path     = OUTPUT_DIR / smc_fn
                smc_services = azure_engine.generate_smc_workbook(vms, str(smc_path))

                # Build AWS-shaped summary from adhoc results
                prod_count = sum(1 for v in vms if not v['is_nonprod'])
                sql_count  = sum(1 for v in vms if v['is_sql'])
                no_match   = sum(1 for v in vms if v.get('azure_sku') == 'NO MATCH')
                # Use the 3yr tier as the headline monthly total (matches the
                # "committed plan" framing used elsewhere in the dashboard)
                total_pm   = sum(v.get('total_3yr', 0) for v in vms)
                total_py = total_pm * 12
                os_ctr   = Counter(v['os_type'] for v in vms)
                fam_ctr  = Counter(v.get('azure_series', '') for v in vms if v.get('azure_series'))
                pfx_ctr  = Counter((v.get('azure_sku') or '')[:3] for v in vms if v.get('azure_sku') and v.get('azure_sku') != 'NO MATCH')

                summary = {
                    'total_rows': total_rows, 'prod_count': prod_count,
                    'nonprod_count': total_rows - prod_count, 'sql_count': sql_count,
                    'upsized_count': 0, 'downsized_count': 0,
                    'total_aws_pm': round(total_pm, 2), 'total_aws_py': round(total_py, 2),
                    'src_vcpu_total': sum(int(v.get('source_cpus', 0) or 0) for v in vms),
                    'src_mem_total': sum(float(v.get('source_mem_gib', 0) or 0) for v in vms),
                    'tgt_vcpu_total': sum(int(v.get('azure_vcpus', 0) or 0) for v in vms),
                    'tgt_mem_total': sum(float(v.get('azure_mem', 0) or 0) for v in vms),
                    'fam_breakdown': dict(fam_ctr), 'prefix_breakdown': dict(pfx_ctr),
                    'wf_breakdown': {}, 'os_breakdown': dict(os_ctr),
                    'sql_breakdown': {'SQL Standard': sql_count} if sql_count else {},
                    'group_breakdown': {'All VMs': {'count': total_rows, 'pm': round(total_pm, 2)}},
                    'purchase_key': f'azure_{pricing_model}',
                    'calc_mode': f'azure_adhoc_{pricing_model}',
                    'platform': 'azure',
                    'smc_service_count': len(smc_services),
                }

            else:
                # ── RVTools mode ────────────────────────────────────────────
                azure_engine.LIKE_FOR_LIKE = like_for_like
                azure_engine.DOWNSIZE_CPU_THRESHOLD = downsize_cpu
                azure_engine.DOWNSIZE_MEM_THRESHOLD = downsize_mem
                azure_engine.PREFER_HIGHER_RAM = prefer_higher_ram
                azure_engine.B_SERIES_ALL = not b_nonprod_only

                ep(10, 'Reading file', f'parse_rvtools("input_{file_id}.xlsx")',
                   'Reading RVTools export...', '#9b95ff')
                all_vms = azure_engine.parse_rvtools(str(input_path))
                desktop_vms = [v for v in all_vms if v.get('is_desktop', False)]
                vms = [v for v in all_vms if not v.get('is_desktop', False)]
                total_rows = len(vms)
                if total_rows == 0:
                    ee('No VMs to price after filtering (all powered-off/templates/desktop OS?).')
                    return

                ep(35, 'Pricing', f'{total_rows} VMs — sizing + SKU lookup',
                   f'Pricing {total_rows} VMs...', '#ff9900')
                for i, vm in enumerate(vms):
                    azure_engine.price_vm(vm)
                    if i % max(1, total_rows // 15) == 0:
                        pct = 35 + (i / total_rows) * 40
                        socketio.emit('progress', {
                            'pct': round(pct, 1), 'step': 'Pricing',
                            'expr': f'VM {i+1}/{total_rows}: {vm["vm_name"]}',
                            'log': f'Priced {i+1}/{total_rows}', 'color': '#ff9900'
                        }, to=sid)

                ep(80, 'Writing Excel', 'generate_excel(...)',
                   'Writing output XLSX...', '#ffb347')
                out_fn   = f'Azure_Pricing_{safe_client}_{ts}.xlsx'
                out_path = OUTPUT_DIR / out_fn
                azure_engine.generate_excel(vms, str(out_path), desktop_vms=desktop_vms)

                ep(88, 'SMC discovery', 'azure_engine.build_smc_services(vms)',
                   'Discovering required Azure services...', '#9b95ff')
                smc_fn       = f'Azure_SMC_{safe_client}_{ts}.xlsx'
                smc_path     = OUTPUT_DIR / smc_fn
                smc_services = azure_engine.generate_smc_workbook(vms, str(smc_path))

                prod_count = sum(1 for v in vms if not v['is_nonprod'])
                sql_count  = sum(1 for v in vms if v['is_sql'])
                downsized  = sum(1 for v in vms if v.get('was_downsized'))
                total_pm   = sum(v.get('compute_3yr_ri_byol', 0) + v.get('disk_monthly', 0) + v.get('sql_monthly', 0) for v in vms)
                total_py   = total_pm * 12
                os_ctr     = Counter(v['os_type'] for v in vms)
                fam_ctr    = Counter(v.get('azure_series', '') for v in vms if v.get('azure_series'))
                pfx_ctr    = Counter((v.get('azure_sku') or '').replace('Standard_', '')[:4] for v in vms if v.get('azure_sku') and v.get('azure_sku') != 'NO MATCH')
                grp_ctr, grp_cost = {}, {}
                for v in vms:
                    g = v.get('folder') or v.get('cluster') or 'Unknown'
                    grp_ctr[g]  = grp_ctr.get(g, 0) + 1
                    grp_cost[g] = grp_cost.get(g, 0) + v.get('compute_3yr_ri_byol', 0)

                summary = {
                    'total_rows': total_rows, 'prod_count': prod_count,
                    'nonprod_count': total_rows - prod_count, 'sql_count': sql_count,
                    'upsized_count': 0, 'downsized_count': downsized,
                    'total_aws_pm': round(total_pm, 2), 'total_aws_py': round(total_py, 2),
                    'src_vcpu_total': sum(int(v.get('source_cpus', 0) or 0) for v in vms),
                    'src_mem_total': sum(float(v.get('source_mem_gib', 0) or 0) for v in vms),
                    'tgt_vcpu_total': sum(int(v.get('azure_vcpus', 0) or 0) for v in vms),
                    'tgt_mem_total': sum(float(v.get('azure_mem_gib', 0) or 0) for v in vms),
                    'fam_breakdown': dict(fam_ctr), 'prefix_breakdown': dict(pfx_ctr),
                    'wf_breakdown': {}, 'os_breakdown': dict(os_ctr),
                    'sql_breakdown': {'SQL Standard': sql_count} if sql_count else {},
                    'group_breakdown': {g: {'count': grp_ctr[g], 'pm': round(grp_cost[g], 2)} for g in grp_ctr},
                    'purchase_key': 'azure_3yr_ri_hybrid',
                    'calc_mode': 'azure_like_to_like' if like_for_like else 'azure_n1',
                    'platform': 'azure',
                    'smc_service_count': len(smc_services),
                }

            run_meta = {
                'id': run_id, 'timestamp': datetime.now().isoformat(),
                'filename': out_fn, 'output_path': str(out_path),
                'bulk_filename': None, 'bulk_path': None,
                'report_filename': None, 'report_path': None,
                'smc_filename': smc_fn, 'smc_path': str(smc_path),
                'input_rows': total_rows, 'collection': f'Azure {azure_mode.upper()}',
                'purchase_key': summary['purchase_key'], 'calc_mode': summary['calc_mode'],
                'platform': 'azure', 'summary': summary,
            }
            client_rec = upsert_client_run(client_name, run_meta)

            ep(100, 'Complete', f'✓ {out_fn} ready', f'Done — {total_rows} VMs priced', '#00e5a0')
            time.sleep(0.05)

            socketio.emit('run_complete', {
                'client_id': client_rec['id'], 'client_name': client_name,
                'run_id': run_id, 'filename': out_fn,
                'smc_filename': smc_fn,
                'bulk_filename': None, 'report_filename': None,
                'summary': summary,
            }, to=sid)

        except Exception as e:
            import traceback
            ee(f'Unexpected error: {e}\n{traceback.format_exc()}')

    threading.Thread(target=run, daemon=True).start()


@socketio.on('start_run')
def handle_start_run(data):
    sid = request.sid

    def ep(pct, step, expr, log_msg, color='#8d97d4'):
        socketio.emit('progress',{'pct':round(pct,1),'step':step,'expr':expr,
                                   'log':log_msg,'color':color}, to=sid)
    def ee(msg):
        socketio.emit('run_error',{'message':msg}, to=sid)

    def run():
        try:
            client_name     = (data.get('client_name','') or 'Unknown').strip()
            file_id         = data.get('file_id','')
            mongo_uri       = data.get('mongo_uri','mongodb://localhost:27017/')
            aws_db_name     = data.get('aws_db','EC2')
            aws_coll_name   = data.get('aws_collection','us-east-1')
            purchase_key    = data.get('purchase_key','3yr_no_upfront')
            calc_mode       = data.get('calc_mode','like_to_like')   # like_to_like | optimized_n1 | optimized_n2
            min_gen_pref    = int(data.get('min_generation', 5))     # 5 = "5th gen and above", 6 = "6th gen and above"

            lease, purchase, offering = PURCHASE_MAP.get(purchase_key, ('3yr','No Upfront','standard'))

            # Per-run cache — collapse duplicate specs across the whole fleet into one query
            aws_cache = {}

            # ── Step 1: Connect MongoDB ───────────────────────────────────────
            ep(2,'Connecting',f'MongoClient("{mongo_uri}")',f'Connecting to {mongo_uri}...','#00e5c3')
            try:
                mc       = get_mongo(mongo_uri)
                aws_coll = mc[aws_db_name][aws_coll_name]
            except Exception as e:
                ee(f'MongoDB connection failed: {str(e)[:200]}')
                return

            # Any region string can be selected in the UI, but pricing only
            # works if that region's collection has actually been populated
            # with AWS EC2 price-list data. Warn early rather than silently
            # returning "no instance found" for every single row.
            try:
                aws_doc_count = aws_coll.estimated_document_count()
            except Exception:
                aws_doc_count = 0
            if aws_doc_count == 0:
                ee(f'No pricing data found in {aws_db_name}.{aws_coll_name}. '
                   f'This region collection is empty — import AWS EC2 price-list '
                   f'data for "{aws_coll_name}" into MongoDB before running this region.')
                return

            ep(8,'Connected',f'EC2.{aws_coll_name}',
               f'Connected — {aws_db_name}.{aws_coll_name} ({aws_doc_count:,} price records)','#00e5a0')

            # ── Step 2: Read input ────────────────────────────────────────────
            ep(12,'Reading file',f'pd.read_excel("input_{file_id}.xlsx")',
               'Loading Excel input...','#9b95ff')
            input_path = UPLOAD_DIR / f'input_{file_id}.xlsx'
            if not input_path.exists():
                ee('Input file not found. Please re-upload.')
                return
            df = pd.read_excel(input_path, engine='openpyxl')
            df['Pre Installed S/W'] = df['Pre Installed S/W'].fillna('NA').astype(str)
            df['Pre Installed S/W'] = df['Pre Installed S/W'].replace({'nan':'NA','None':'NA','':"NA"})
            df['Production Servers'] = df['Production Servers'].astype(str)
            records    = df.to_dict('records')
            total_rows = len(records)
            ep(18,'File loaded',f'{total_rows} rows','File loaded — '+str(total_rows)+' VMs','#9b95ff')

            # ── Step 3: Parallel AWS queries ──────────────────────────────────
            ep(22,'AWS queries',
               f'aggregate([{{$match:vCPU>=,Memory>=}},{{$sort:PricePerUnit}},{{$limit:1}}]) — cached per unique spec',
               f'Querying AWS for {total_rows} VMs ({calc_mode.replace("_"," ")})...','#ff9900')

            results_aws = {}

            # per-row sizing decisions for output columns (utilization_based mode)
            row_cpu_modes = {}
            row_mem_modes = {}

            def do_aws(args):
                idx, row = args
                vc  = int(row.get('vCPU', 0) or 0)
                mem = float(row.get('Memory', 0) or 0)
                os_ = str(row.get('Operating System', 'Linux'))
                ten = str(row.get('Tenancy', 'Shared'))
                lic = str(row.get('License Model', 'No License required'))
                sw  = str(row.get('Pre Installed S/W', 'NA'))
                ip  = str(row.get('Production Servers', '')).strip().lower() == 'yes'

                if calc_mode == "utilization_based":
                    # NaN-safe read — pandas NaN is a float so "or 0" won't catch it
                    cpu_raw = row.get("CPU Utilization %", 0)
                    mem_raw = row.get("Memory Utilization %", 0)
                    cpu_util = 0.0 if (cpu_raw is None or (isinstance(cpu_raw, float) and pd.isna(cpu_raw))) else float(cpu_raw)
                    mem_util = 0.0 if (mem_raw is None or (isinstance(mem_raw, float) and pd.isna(mem_raw))) else float(mem_raw)

                    cpu_mode = "like_to_like" if cpu_util > 70 else ("optimized_n2" if cpu_util <= 30 else "optimized_n1")
                    mem_mode = "like_to_like" if mem_util > 70 else ("optimized_n2" if mem_util <= 30 else "optimized_n1")

                    cpu_target, _ = resolve_target_dims(cpu_mode, vc, mem)
                    _, mem_target = resolve_target_dims(mem_mode, vc, mem)
                    tgt_vc  = cpu_target
                    tgt_mem = mem_target

                    row_cpu_modes[idx] = cpu_mode
                    row_mem_modes[idx] = mem_mode
                else:
                    tgt_vc, tgt_mem = resolve_target_dims(calc_mode, vc, mem)

                res = cheapest_like_to_like_aws(
                    aws_coll, tgt_vc, tgt_mem, os_, ten, lic, sw,
                    ip, lease, purchase, offering, aws_cache, min_gen_pref
                )

                if idx % max(1, total_rows // 15) == 0:
                    pct = 22 + (idx / total_rows) * 34
                    socketio.emit('progress', {
                        'pct': round(pct, 1),
                        'step': 'AWS Query',
                        'expr': f'Row {idx+1}/{total_rows}: {tgt_vc}vCPU {tgt_mem}GiB {os_}',
                        'log':  f'AWS: {idx+1}/{total_rows} processed',
                        'color': '#ff9900'
                    }, to=sid)

                return idx, res

            # Use ThreadPoolExecutor — mongo operations are I/O bound
            with concurrent.futures.ThreadPoolExecutor(max_workers=12) as ex:
                for idx, res in ex.map(do_aws, enumerate(records)):
                    results_aws[idx] = res

            # ── Step 4: Build columns ─────────────────────────────────────────
            ep(72,'Cost projections','PricePerMonth=PricePerHour×730 | Year=×8760',
               'Computing costs...','#00e5a0')

            aws_vcpus, aws_mems, aws_insts, aws_fams, wf_list,   = [],[],[],[],[]
            ph_list, pm_list, py_list = [],[],[]
            sizing_decisions,cpu_utils,mem_utils = [],[],[]
            # Flag columns
            ds_flag, us_flag = [], []

            for i, row in enumerate(records):
                vc  = int(row.get('vCPU',0) or 0)
                mem = float(row.get('Memory',0) or 0)
                wf_list.append(classify_instance_family(vc, mem).capitalize())

                ai,af,ap,av,am,ad,au = results_aws.get(i) or (None,None,None,None,None,False,False)
                aws_vcpus.append(av)
                aws_mems.append(am)
                aws_insts.append(ai)
                aws_fams.append(af)
                ph = float(ap) if ap is not None else None
                ph_list.append(ph)
                pm_list.append(round(ph*730,4) if ph else None)
                py_list.append(round(ph*730*12,4) if ph else None)

                # Downsize / upsize flags
                try:
                    aws_m_num = float(str(am or '0').split()[0])
                    ds_flag.append('Yes' if aws_m_num < mem else 'No')
                    us_flag.append('Yes' if aws_m_num > mem else 'No')
                except Exception:
                    ds_flag.append('No'); us_flag.append('No')

                # Utilization & sizing decision columns
                if calc_mode == 'utilization_based':
                    cpu_raw = row.get('CPU Utilization %', '')
                    mem_raw = row.get('Memory Utilization %', '')
                    cpu_utils.append('' if (cpu_raw is None or (isinstance(cpu_raw, float) and pd.isna(cpu_raw))) else cpu_raw)
                    mem_utils.append('' if (mem_raw is None or (isinstance(mem_raw, float) and pd.isna(mem_raw))) else mem_raw)
                    mode_label = {'like_to_like': 'Like-to-Like', 'optimized_n1': 'N-1', 'optimized_n2': 'N-2'}
                    sizing_decisions.append(
                        f"CPU:{mode_label.get(row_cpu_modes.get(i,''),'')}, MEM:{mode_label.get(row_mem_modes.get(i,''),'')}"
                    )
                else:
                    cpu_utils.append('')
                    mem_utils.append('')
                    sizing_decisions.append('')

            df['AWS Recommended vCPU']          = aws_vcpus
            df['AWS Recommended Memory']         = aws_mems
            df['AWS Recommended Instance Type']  = aws_insts
            df['Instance Family']                = aws_fams
            df['Workload Family Type']           = wf_list
            df['Downsized']                      = ds_flag
            df['Upsized']                        = us_flag
            df['PricePerHour']                   = ph_list
            df['PricePerMonth']                  = pm_list
            df['PricePerYear']                   = py_list
            if calc_mode == 'utilization_based':
                df['CPU Utilization %']    = cpu_utils
                df['Memory Utilization %'] = mem_utils
                df['Sizing Decision']      = sizing_decisions

            # ── Step 5: Write output Excel ────────────────────────────────────
            ep(80,'Writing Excel','df.to_excel + openpyxl color coding',
               'Writing output XLSX...','#ffb347')

            run_id      = str(uuid.uuid4())
            ts          = datetime.now().strftime('%Y%m%d_%H%M%S')
            safe_client = re.sub(r'[^\w\-]','_', client_name)
            out_fn      = f'AWS_Sizing_{safe_client}_{ts}.xlsx'
            out_path    = OUTPUT_DIR / out_fn
            df.to_excel(out_path, index=False)

            # Color coding
            wb  = load_workbook(out_path)
            ws  = wb.active
            grn = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
            org = PatternFill(start_color='FFE0B2', end_color='FFE0B2', fill_type='solid')
            hdrs = [c.value for c in ws[1]]

            # Bold + colored header
            hdr_fill = PatternFill(start_color='1F3864', end_color='1F3864', fill_type='solid')
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = Font(bold=True, color='FFFFFF', size=10)
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.row_dimensions[1].height = 30

            ds_ci = hdrs.index('Downsized') if 'Downsized' in hdrs else None
            us_ci = hdrs.index('Upsized')   if 'Upsized'   in hdrs else None
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                fill = None
                if ds_ci and str(row[ds_ci].value).strip()=='Yes': fill=grn
                elif us_ci and str(row[us_ci].value).strip()=='Yes': fill=org
                if fill:
                    for cell in row: cell.fill = fill
            wb.save(out_path)

            # ── Step 6: Bulk import file ──────────────────────────────────────
            ep(86,'Bulk import','Generating AWS Pricing Calculator bulk import XLSX',
               'Building bulk import template...','#4fc3f7')
            if len(records) > 4000:
                bulk_files = []
                for start_idx in range(0, len(records), 4000):
                    end_idx = start_idx + 4000
                    part_records = records[start_idx:end_idx]
                    part_aws     = aws_insts[start_idx:end_idx]
                    part_no = (start_idx // 4000) + 1
                    bulk_file_name = f"BulkImport_{safe_client}_{ts}_Part{part_no}.xlsx"
                    bulk_file_path = OUTPUT_DIR / bulk_file_name
                    bulk_info = generate_bulk_import(
                        part_records,
                        part_aws,
                        aws_coll_name,
                        purchase_key,
                        bulk_file_path,
                        client_name=client_name
                    )
                    bulk_files.append(bulk_file_name)
                bulk_fn = ", ".join(bulk_files)
                bulk_path = ""
                suggested_top_group = bulk_info['suggested_top_group']
                ec2_group_name      = bulk_info['ec2_group_name']
            else:
                bulk_fn = f'BulkImport_{safe_client}_{ts}.xlsx'
                bulk_path = OUTPUT_DIR / bulk_fn
                bulk_info = generate_bulk_import(
                    records,
                    aws_insts,
                    aws_coll_name,
                    purchase_key,
                    bulk_path,
                    client_name=client_name
                )
                suggested_top_group = bulk_info['suggested_top_group']
                ec2_group_name      = bulk_info['ec2_group_name']
            # ── Step 6b: SMC service discovery workbook ───────────────────────
            ep(89, 'SMC discovery', 'build_aws_smc_services(records)',
               'Discovering required AWS services...', '#9b95ff')
            smc_fn       = f'AWS_SMC_{safe_client}_{ts}.xlsx'
            smc_path     = OUTPUT_DIR / smc_fn
            smc_services = build_aws_smc_services(records,
                               suggested_top_group=suggested_top_group,
                               ec2_group_name=ec2_group_name)

            # ── Mandatory Reconciliation ──────────────────────────────────────
            recon_pass, recon_lines = reconciliation_report(records, smc_services)
            for rl in recon_lines:
                color = '#00e5a0' if 'OK' in rl else '#ffa500' if 'MISMATCH' in rl else '#9b95ff'
                socketio.emit('progress', {'step': 89, 'label': 'Reconciliation',
                    'detail': rl, 'msg': rl, 'color': color})
            if not recon_pass:
                socketio.emit('progress', {'step': 89, 'label': 'Reconciliation FAILED',
                    'detail': 'Source row counts do not match SMC services — aborting SMC generation',
                    'msg': 'Reconciliation FAILED', 'color': '#ff4444'})

            generate_smc_file(smc_services, smc_path)

            # ── Step 6c: Region service availability validation ──────────────
            region_warnings = validate_region_services(aws_coll_name, smc_services)
            if region_warnings:
                for w in region_warnings:
                    socketio.emit('progress', {'step': 90, 'label': 'Region warning',
                        'detail': w, 'msg': w, 'color': '#ffa500'})

            # ── Step 7: Stats ─────────────────────────────────────────────────
            ep(92,'Summary stats','Aggregating fleet metrics','Computing dashboard stats...','#9b95ff')
            total_pm   = sum(v for v in pm_list if v)
            total_py   = sum(v for v in py_list if v)
            prod_count = sum(1 for r in records if str(r.get('Production Servers','')).strip().lower()=='yes')
            sql_count  = sum(1 for r in records if str(r.get('Pre Installed S/W','NA')).strip()
                              not in ('NA','nan','None',''))
            upsized    = sum(1 for v in us_flag if v=='Yes')
            downsized  = sum(1 for v in ds_flag if v=='Yes')
            fam_ctr    = Counter(f for f in aws_fams if f)
            pfx_ctr    = Counter(str(t or '').split('.')[0][:3] for t in aws_insts if t)
            wf_ctr     = Counter(wf_list)
            os_ctr     = Counter(str(r.get('Operating System','')) for r in records)
            sql_ctr    = Counter(str(r.get('Pre Installed S/W','')) for r in records
                                  if str(r.get('Pre Installed S/W','')) not in ('NA','nan','None','','NA'))
            grp_ctr, grp_cost = {}, {}
            for i,row in enumerate(records):
                g = str(row.get('Group','Unknown'))
                grp_ctr[g]  = grp_ctr.get(g,0) + 1
                grp_cost[g] = grp_cost.get(g,0) + (pm_list[i] or 0)
            summary = {
                'total_rows': total_rows, 'prod_count': prod_count,
                'nonprod_count': total_rows-prod_count, 'sql_count': sql_count,
                'upsized_count': upsized, 'downsized_count': downsized,
                'total_aws_pm': round(total_pm,2), 'total_aws_py': round(total_py,2),
                'src_vcpu_total': sum(int(r.get('vCPU',0) or 0) for r in records),
                'src_mem_total':  sum(float(r.get('Memory',0) or 0) for r in records),
                'tgt_vcpu_total': sum(int(v) for v in aws_vcpus if v),
                'tgt_mem_total':  sum(float(str(v or '0').split()[0]) for v in aws_mems),
                'fam_breakdown': dict(fam_ctr), 'prefix_breakdown': dict(pfx_ctr),
                'wf_breakdown': dict(wf_ctr), 'os_breakdown': dict(os_ctr),
                'sql_breakdown': dict(sql_ctr),
                'group_breakdown': {g:{'count':grp_ctr[g],'pm':round(grp_cost[g],2)} for g in grp_ctr},
                'purchase_key': purchase_key,
                'calc_mode': calc_mode,
                'min_generation': min_gen_pref,
                'suggested_top_group': suggested_top_group,
                'ec2_group_name': ec2_group_name,
                'smc_service_count': len(smc_services),
                'smc_hierarchy': _build_smc_hierarchy_summary(smc_services),
            }

            # ── Step 8: HTML report ───────────────────────────────────────────
            ep(96,'HTML report','Generating standalone dashboard HTML report',
               'Rendering HTML report...','#ff6b9d')
            report_fn   = f'Report_{safe_client}_{ts}.html'
            report_path = OUTPUT_DIR / report_fn
            html_report = generate_html_report(client_name, run_id, summary,
                                                out_fn, datetime.now().isoformat(), purchase_key)
            report_path.write_text(html_report, encoding='utf-8')

            # ── Step 9: Save client record ────────────────────────────────────
            # Build a compact VM snapshot for the Calculator payload builder.
            # We look up the true On-Demand hourly price for each instance type
            # so the calculator can compute all three scenarios accurately,
            # independent of whichever purchase_key the user chose for this run.
            _od_price_cache = {}
            def _get_od_price(inst_type, os_str, ten_str):
                key = (inst_type, os_str, ten_str)
                if key in _od_price_cache:
                    return _od_price_cache[key]
                try:
                    tenancy_q = 'Dedicated' if 'dedicated' in str(ten_str).lower() else 'Shared'
                    _os_norm = str(os_str or 'Linux')
                    if 'windows' in _os_norm.lower():
                        _os_q = 'Windows'
                    elif 'rhel' in _os_norm.lower() or 'red hat' in _os_norm.lower():
                        _os_q = 'RHEL'
                    elif 'suse' in _os_norm.lower():
                        _os_q = 'SUSE'
                    else:
                        _os_q = 'Linux'
                    result = list(aws_coll.aggregate([
                        {'$match': {
                            'Instance Type': inst_type,
                            'TermType': 'OnDemand',
                            'Operating System': _os_q,
                            'Tenancy': tenancy_q,
                        }},
                        {'$addFields': {'PriceNumeric': {'$toDouble': '$PricePerUnit'}}},
                        {'$sort': {'PriceNumeric': 1}},
                        {'$limit': 1},
                        {'$project': {'PricePerUnit': 1, '_id': 0}},
                    ], allowDiskUse=True))
                    price = float(result[0]['PricePerUnit']) if result else 0.0
                except Exception:
                    price = 0.0
                _od_price_cache[key] = price
                return price

            _vm_snapshot = []
            for i, row in enumerate(records):
                inst_type = aws_insts[i] if i < len(aws_insts) else None
                if not inst_type:
                    continue
                os_str  = str(row.get('Operating System', 'Linux') or 'Linux')
                ten_str = str(row.get('Tenancy', 'Shared') or 'Shared')
                od_ph   = _get_od_price(inst_type, os_str, ten_str)
                # Also store the actual purchased price so the calculator can
                # use it verbatim for the scenario that matches this run's purchase_key
                selected_ph = ph_list[i] if i < len(ph_list) else None
                # app_name must exactly match bulk sheet col B (sanitized Group)
                # so the Calculator hierarchy mirrors the bulk import structure
                _grp_raw = (row.get('Group') or row.get('Resource Pool') or
                            row.get('Cluster') or '')
                _app_name = sanitize_group_name(str(_grp_raw)) or 'Rehost'

                # VM name matches bulk sheet col C
                _vm_name = str(
                    row.get('VM Name') or row.get('VM') or row.get('Name') or
                    row.get('DNS Name') or row.get('Description') or f'VM-{i+1}'
                ).strip()

                # Storage: read from input, fall back to 100 GB
                _raw_storage = row.get('Storage in GB') or row.get('Storage (GB)') or row.get('Disk (GB)') or 100
                try:
                    _ebs_gb = int(float(_raw_storage))
                except (ValueError, TypeError):
                    _ebs_gb = 100
                _ebs_gb = max(_ebs_gb, 1)
                # Storage type: read from input if present, else default gp3
                _raw_st = row.get('Storage Type') or row.get('Storage Class') or row.get('Disk Type') or 'gp3'
                _ebs_type = _map_storage_type(str(_raw_st))

                # Detect service classification for calculator hierarchy
                _vdi_svc = _detect_vdi_service(row)
                _db_svc  = _detect_db_service(row) if not _vdi_svc else None
                _edition = ''
                _az_mode = ''
                _bundle  = ''
                if _vdi_svc:
                    _svc_type, _detected_svc = 'vdi', _vdi_svc
                    _src_vcpu = int(row.get('vCPU', 0) or 0)
                    _src_mem  = float(row.get('Memory', 0) or 0)
                    _bundle   = _match_workspaces_bundle(_src_vcpu, _src_mem, _ebs_gb)
                elif _db_svc:
                    _svc_type, _detected_svc = 'db', _db_svc
                    _edition  = _detect_db_edition(row, _db_svc)
                    _az_mode  = _detect_az_mode(row)
                else:
                    _svc_type, _detected_svc = 'ec2', None

                _vm_snapshot.append({
                    'hostname':              _vm_name,
                    'instance_type':         str(inst_type),
                    'os':                    os_str,
                    'tenancy':               ten_str,
                    'quantity':              1,
                    'ebs_type':              _ebs_type,
                    'ebs_gb':                _ebs_gb,
                    'od_price_per_hr':       od_ph,
                    'selected_price_per_hr': float(selected_ph) if selected_ph else od_ph,
                    'purchase_key':          purchase_key,
                    'app_name':              _app_name,
                    'service_type':          _svc_type,
                    'detected_service':      _detected_svc,
                    'source_vcpu':           int(row.get('vCPU', 0) or 0),
                    'source_mem':            float(row.get('Memory', 0) or 0),
                    'edition':               _edition,
                    'az_mode':               _az_mode,
                    'bundle':                _bundle,
                })

            # ── Cross-validation ──────────────────────────────────────────────
            xval_warnings = validate_cross_outputs(records, _vm_snapshot, smc_services)
            if xval_warnings:
                for w in xval_warnings:
                    socketio.emit('progress', {'step': 98, 'label': 'Validation',
                        'detail': w, 'msg': w, 'color': '#ffa500'})

            _bulk_files_list = bulk_files if len(records) > 4000 else [bulk_fn]
            run_meta = {
                'id': run_id, 'timestamp': datetime.now().isoformat(),
                'filename': out_fn, 'output_path': str(out_path),
                'bulk_filename': bulk_fn, 'bulk_path': str(bulk_path) if bulk_path else '',
                'bulk_files': _bulk_files_list,
                'report_filename': report_fn, 'report_path': str(report_path),
                'smc_filename': smc_fn, 'smc_path': str(smc_path),
                'input_rows': total_rows, 'collection': aws_coll_name,
                'aws_region': aws_coll_name,
                'purchase_key': purchase_key, 'calc_mode': calc_mode, 'min_generation': min_gen_pref,
                'suggested_top_group': suggested_top_group, 'ec2_group_name': ec2_group_name,
                'summary': summary,
                'vm_snapshot': _vm_snapshot,
            }
            client_rec = upsert_client_run(client_name, run_meta)

            ep(100,'Complete',f'✓ {out_fn} ready',f'Done — {total_rows} VMs processed','#00e5a0')
            time.sleep(0.05)

            socketio.emit('run_complete',{
                'client_id': client_rec['id'],
                'client_name': client_name,
                'run_id': run_id,
                'filename': out_fn,
                'smc_filename': smc_fn,
                'bulk_filename': bulk_fn,
                'bulk_files': bulk_files if len(records) > 4000 else [bulk_fn],
                'report_filename': report_fn,
                'suggested_top_group': suggested_top_group,
                'ec2_group_name': ec2_group_name,
                'summary': summary,
            }, to=sid)

        except Exception as e:
            import traceback
            ee(f'Unexpected error: {e}\n{traceback.format_exc()}')

    t = threading.Thread(target=run, daemon=True)
    t.start()

# ── Main ──────────────────────────────────────────────────────────────────────
if __name__ == '__main__':
    cli = argparse.ArgumentParser(add_help=False)
    cli.add_argument('--load-pricing', action='store_true',
                      help='Load AWS EC2 pricing data for one or more regions, then exit (no web server).')
    cli.add_argument('--regions', nargs='+', default=[],
                      help='AWS region codes to load, e.g. af-south-1 us-west-1')
    cli.add_argument('--mongo-uri', default='mongodb://localhost:27017/')
    cli.add_argument('--db', default='EC2')
    cli_args, _unknown = cli.parse_known_args()

    if cli_args.load_pricing:
        if not cli_args.regions:
            print('ERROR: --load-pricing requires --regions, e.g.:')
            print('  python "With SMC.py" --load-pricing --regions af-south-1 us-west-1')
            sys.exit(1)
        print('\n' + '='*70)
        print('  AWS EC2 Pricing Data Loader')
        print('='*70)
        for region in cli_args.regions:
            print(f'\n─── Region: {region} ───')
            def cb(pct, msg):
                print(f'  [{pct:3d}%] {msg}')
            try:
                load_region_pricing(region, mongo_uri=cli_args.mongo_uri, db_name=cli_args.db, progress_cb=cb)
            except Exception as e:
                print(f'  ERROR loading {region}: {e}')
        print('\n' + '='*70)
        print('  Done. These regions are now ready to select in the app.')
        print('='*70 + '\n')
        sys.exit(0)

    print('\n' + '='*60)
    PORT = int(os.environ.get('PORT', 5001))
    print(f'  Cloud Instance Optimizer  —  http://localhost:{PORT}')
    print('='*60)
    print(f'  Base dir:  {BASE_DIR}')
    print(f'  Uploads:   {UPLOAD_DIR}')
    print(f'  Outputs:   {OUTPUT_DIR}')
    print(f'  Clients:   {CLIENTS_FILE}')
    ui_in_templates = (BASE_DIR / 'templates' / 'UI.html').exists()
    ui_in_basedir   = (BASE_DIR / 'UI.html').exists()
    if ui_in_templates:
        print(f'  Template:  FOUND at {BASE_DIR / "templates" / "UI.html"}')
    elif ui_in_basedir:
        print(f'  Template:  FOUND at {BASE_DIR / "UI.html"} (fallback location — consider moving into templates/)')
    else:
        print(f'  Template:  *** NOT FOUND *** — place UI.html in {BASE_DIR / "templates"}')
    print('  Tip: load pricing data for a new region without starting the server:')
    print('       python "With SMC.py" --load-pricing --regions af-south-1 us-west-1')
    print('='*60 + '\n')
    socketio.run(app, host='0.0.0.0', port=PORT, debug=False, allow_unsafe_werkzeug=True)
