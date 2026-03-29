import os, re, io, time, threading, uuid, subprocess, sys
from flask import Flask, render_template, request, jsonify, send_file
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests

app = Flask(__name__)
jobs = {}

# ── Auto-install Playwright browser on startup ────────────────────────────────
def ensure_browser():
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            browser.close()
        return True
    except Exception:
        print("=" * 55)
        print("Installing Playwright browser (one-time, ~1 min)...")
        print("=" * 55)
        subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], check=True)
        return True

# ── Extractors ────────────────────────────────────────────────────────────────
def extract_emails(text):
    found = re.findall(r'[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}', text)
    bad = ['example.', 'yourname', 'noreply', 'no-reply', 'sentry', 'wixpress',
           'schema.org', 'w3.org', 'jquery', 'bootstrap', 'cloudflare',
           '@2x', '@3x', '.png', '.jpg', '.gif', 'email@', 'user@', 'test@',
           'support@sentry', 'postmaster', 'mailer-daemon', 'wordpress',
           'protection', 'domain.com', 'youremail', 'address@']
    clean = []
    for e in found:
        el = e.lower()
        if not any(b in el for b in bad) and len(e) < 80:
            clean.append(e)
    return list(dict.fromkeys(clean))

def extract_phone(text):
    # Look for phone patterns - prefer ones with country codes
    patterns = [
        r'\+1[\s\-\.]?\(?\d{3}\)?[\s\-\.]?\d{3}[\s\-\.]?\d{4}',  # US +1
        r'\(\d{3}\)[\s\-\.]?\d{3}[\s\-\.]?\d{4}',                  # (555) 123-4567
        r'\d{3}[\s\-\.]\d{3}[\s\-\.]\d{4}',                         # 555-123-4567
        r'\+\d{1,3}[\s\-\.]?\d{2,4}[\s\-\.]?\d{3,4}[\s\-\.]?\d{3,4}',  # International
        r'\d{10,11}',                                                # Plain digits
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            val = m.group(0).strip()
            digits = re.sub(r'\D', '', val)
            if 7 <= len(digits) <= 15:
                return val
    return ''

def extract_socials(html):
    out = {}
    for name, pat in [
        ('Facebook',  r'(?:https?://)?(?:www\.)?facebook\.com/(?!sharer|share|dialog|plugins|tr\b|login|home|pg)[^\s"\'<>?&#]{3,60}'),
        ('Instagram', r'(?:https?://)?(?:www\.)?instagram\.com/(?!p/|explore|accounts)[^\s"\'<>?&#/]{3,40}'),
        ('LinkedIn',  r'(?:https?://)?(?:www\.)?linkedin\.com/(?:company|in)/[^\s"\'<>?&#/]{3,60}'),
        ('Twitter/X', r'(?:https?://)?(?:www\.)?(?:twitter|x)\.com/(?!share|intent|home|search)[^\s"\'<>?&#]{3,40}'),
        ('YouTube',   r'(?:https?://)?(?:www\.)?youtube\.com/(?:channel/|@|c/)[^\s"\'<>?&#]{3,60}'),
    ]:
        m = re.search(pat, html, re.IGNORECASE)
        if m:
            h = m.group(0)
            if not h.startswith('http'):
                h = 'https://' + h
            out[name] = h
    return out

# ── Website scraper (requests-based, fast) ───────────────────────────────────
HEADERS = {
    'User-Agent': ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                   'AppleWebKit/537.36 (KHTML, like Gecko) '
                   'Chrome/120.0.0.0 Safari/537.36'),
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'en-US,en;q=0.5',
}

def scrape_website_fast(url):
    result = {'email': '', 'phone': '', 'description': '', 'social': ''}
    if not url:
        return result
    try:
        if not url.startswith('http'):
            url = 'https://' + url
        r = requests.get(url, headers=HEADERS, timeout=8, allow_redirects=True)
        html = r.text
        soup = BeautifulSoup(html, 'html.parser')
        text = soup.get_text(separator=' ', strip=True)
        emails = extract_emails(text)

        # try contact/about page if no email on homepage
        if not emails:
            for suffix in ['/contact', '/contact-us', '/about', '/about-us', '/contactus']:
                try:
                    r2 = requests.get(url.rstrip('/') + suffix, headers=HEADERS, timeout=5)
                    e2 = extract_emails(BeautifulSoup(r2.text, 'html.parser').get_text(' '))
                    if e2:
                        emails = e2
                        break
                except Exception:
                    pass

        result['email'] = ', '.join(emails[:2])
        result['phone'] = extract_phone(text)

        meta = (soup.find('meta', attrs={'name': 'description'}) or
                soup.find('meta', attrs={'property': 'og:description'}))
        if meta and meta.get('content'):
            result['description'] = meta['content'][:250].strip()

        result['social'] = ' | '.join(f"{k}: {v}" for k, v in extract_socials(html).items())
    except Exception:
        pass
    return result

# ── Google Maps scraper ───────────────────────────────────────────────────────
def scrape_google_maps(query, max_results, job_id):
    from playwright.sync_api import sync_playwright

    raw = []
    jobs[job_id]['status'] = 'Launching browser...'

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=[
            '--no-sandbox', '--disable-setuid-sandbox',
            '--disable-dev-shm-usage', '--disable-gpu',
            '--disable-blink-features=AutomationControlled',
        ])
        ctx = browser.new_context(
            user_agent=HEADERS['User-Agent'],
            viewport={'width': 1280, 'height': 900},
            locale='en-US',          # Force English results
            timezone_id='America/New_York',
        )
        # Hide webdriver flag
        ctx.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        page = ctx.new_page()
        page.set_default_timeout(25000)

        try:
            # ── Build a precise Google Maps search URL ────────────────────────
            # Use the exact query Google Maps expects: "niche near city, country"
            encoded = requests.utils.quote(query)
            maps_url = f'https://www.google.com/maps/search/{encoded}'
            jobs[job_id]['status'] = f'Opening Google Maps: {query}'
            page.goto(maps_url, wait_until='domcontentloaded')
            time.sleep(2.5)

            # Dismiss consent/cookie popup
            for sel in [
                'button[aria-label*="Accept all"]',
                'button[aria-label*="Accept"]',
                'form:nth-child(2) > button',
                '#L2AGLb',  # Google consent button id
            ]:
                try:
                    page.click(sel, timeout=2000)
                    time.sleep(0.5)
                    break
                except Exception:
                    pass

            # Wait for results feed
            try:
                page.wait_for_selector('div[role="feed"]', timeout=10000)
            except Exception:
                pass

            # Scroll to load more listings
            jobs[job_id]['status'] = 'Loading listings...'
            scroll_rounds = min(max_results // 3 + 6, 25)
            for i in range(scroll_rounds):
                try:
                    feed = page.query_selector('div[role="feed"]')
                    if feed:
                        page.evaluate('(el) => el.scrollTop = el.scrollHeight', feed)
                    else:
                        page.keyboard.press('End')
                    time.sleep(0.9)
                    count = len(page.query_selector_all('a[href*="/maps/place/"]'))
                    jobs[job_id]['status'] = f'Loading... found {count} listings so far'
                    if count >= max_results * 1.2:
                        break
                except Exception:
                    break

            # Collect unique place links
            seen, unique = set(), []
            for el in page.query_selector_all('a[href*="/maps/place/"]'):
                href = el.get_attribute('href')
                if href and href not in seen:
                    seen.add(href)
                    unique.append(href)

            unique = unique[:max_results]
            total = len(unique)
            jobs[job_id]['total'] = total
            jobs[job_id]['status'] = f'Found {total} listings. Extracting details...'

            # ── Extract each listing ──────────────────────────────────────────
            for idx, place_url in enumerate(unique):
                if jobs[job_id].get('cancelled'):
                    break

                jobs[job_id]['progress'] = idx + 1
                jobs[job_id]['status'] = f'Reading business {idx+1} of {total}...'

                try:
                    page.goto(place_url, wait_until='domcontentloaded')
                    time.sleep(1.5)

                    html = page.content()
                    soup = BeautifulSoup(html, 'html.parser')

                    # ── Name ──────────────────────────────────────────────────
                    name = ''
                    for sel in ['h1.DUwDvf', 'h1', '[data-attrid="title"]']:
                        el = page.query_selector(sel)
                        if el:
                            name = el.inner_text().strip()
                            if name:
                                break

                    # ── Category ─────────────────────────────────────────────
                    category = ''
                    for sel in [
                        'button[jsaction*="pane.rating.category"]',
                        'span.DkEaL', 'button.DkEaL',
                        '[jstcache] .fontBodyMedium span',
                    ]:
                        el = page.query_selector(sel)
                        if el:
                            t = el.inner_text().strip()
                            if t and len(t) < 60:
                                category = t
                                break

                    # ── Address ───────────────────────────────────────────────
                    address = ''
                    # Most reliable: aria-label on the address button
                    addr_el = page.query_selector('button[data-item-id="address"]')
                    if addr_el:
                        lbl = addr_el.get_attribute('aria-label') or ''
                        address = lbl.replace('Address: ', '').strip()
                    if not address:
                        # fallback: look for the address text node near pin icon
                        for sel in ['[data-item-id="address"] .fontBodyMedium',
                                    'div.rogA2c div.Io6YTe']:
                            el = page.query_selector(sel)
                            if el:
                                address = el.inner_text().strip()
                                if address:
                                    break

                    # ── Phone ─────────────────────────────────────────────────
                    phone = ''
                    ph_el = page.query_selector('button[data-item-id^="phone:tel:"]')
                    if ph_el:
                        lbl = ph_el.get_attribute('aria-label') or ''
                        phone = lbl.replace('Phone: ', '').strip()
                    if not phone:
                        ph_el2 = page.query_selector('button[data-item-id^="phone"]')
                        if ph_el2:
                            lbl = ph_el2.get_attribute('aria-label') or ''
                            phone = lbl.replace('Phone: ', '').strip()
                    if not phone:
                        # try text extraction
                        phone = extract_phone(soup.get_text(' '))

                    # ── Website ───────────────────────────────────────────────
                    website = ''
                    w_el = page.query_selector('a[data-item-id="authority"]')
                    if w_el:
                        website = w_el.get_attribute('href') or ''
                    if not website:
                        # fallback: find any external link that's not google
                        for a in page.query_selector_all('a[href^="http"]'):
                            href = a.get_attribute('href') or ''
                            if href and 'google' not in href and 'goo.gl' not in href:
                                website = href
                                break

                    # ── Rating ────────────────────────────────────────────────
                    rating = ''
                    r_el = page.query_selector('div.F7nice span[aria-hidden="true"]')
                    if r_el:
                        rating = r_el.inner_text().strip()
                    if not rating:
                        m = re.search(r'"ratingValue":\s*"?([\d.]+)"?', html)
                        if m:
                            rating = m.group(1)

                    # ── Reviews count ─────────────────────────────────────────
                    reviews = ''
                    rv_el = page.query_selector('div.F7nice span[aria-label]')
                    if rv_el:
                        m = re.search(r'([\d,]+)', rv_el.get_attribute('aria-label') or '')
                        if m:
                            reviews = m.group(1)

                    # ── Maps URL (clean) ──────────────────────────────────────
                    maps_url_clean = place_url.split('?')[0]
                    # try to get the canonical /maps/place/NAME/@lat,lng URL
                    canonical = page.url
                    if '/maps/place/' in canonical:
                        maps_url_clean = canonical.split('?')[0]

                    raw.append({
                        'Business Name':  name or '[Unknown]',
                        'Category':       category,
                        'Phone':          phone,
                        'Website':        website,
                        'Address':        address,
                        'Rating':         rating,
                        'Reviews Count':  reviews,
                        'Google Maps URL': maps_url_clean,
                        'Email':          '',
                        'Description':    '',
                        'Social Media':   '',
                    })

                except Exception as e:
                    raw.append({
                        'Business Name':  f'[Error on listing {idx+1}]',
                        'Category': '', 'Phone': '', 'Website': '',
                        'Address': '', 'Rating': '', 'Reviews Count': '',
                        'Google Maps URL': place_url,
                        'Email': '', 'Description': '', 'Social Media': '',
                    })

        except Exception as e:
            jobs[job_id]['error'] = str(e)
        finally:
            browser.close()

    # ── Parallel website scraping ─────────────────────────────────────────────
    to_scrape = [(i, c) for i, c in enumerate(raw) if c.get('Website')]
    if to_scrape:
        n = len(to_scrape)
        done_count = [0]
        jobs[job_id]['status'] = f'Visiting {n} websites in parallel...'

        def fetch(args):
            i, company = args
            return i, scrape_website_fast(company['Website'])

        with ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(fetch, a): a for a in to_scrape}
            for fut in as_completed(futs):
                done_count[0] += 1
                jobs[job_id]['status'] = f'Scanning websites: {done_count[0]}/{n}...'
                try:
                    i, wd = fut.result()
                    if wd['email']:
                        raw[i]['Email'] = wd['email']
                    if wd['phone'] and not raw[i]['Phone']:
                        raw[i]['Phone'] = wd['phone']
                    if wd['description']:
                        raw[i]['Description'] = wd['description']
                    if wd['social']:
                        raw[i]['Social Media'] = wd['social']
                except Exception:
                    pass

    return raw

# ── Filter to only selected fields ────────────────────────────────────────────
# Maps frontend field IDs → internal dict keys
FIELD_MAP = {
    'name':         'Business Name',
    'category':     'Category',
    'phone':        'Phone',
    'email':        'Email',
    'website':      'Website',
    'address':      'Address',
    'rating':       'Rating',
    'reviews':      'Reviews Count',
    'description':  'Description',
    'social':       'Social Media',
    'maps_url':     'Google Maps URL',
}

ALL_COLUMNS = list(FIELD_MAP.values())  # preserves display order

def filter_columns(companies, selected_ids):
    # Always include Business Name as first column
    ordered = [FIELD_MAP[fid] for fid in FIELD_MAP if fid in selected_ids]
    if 'Business Name' not in ordered:
        ordered = ['Business Name'] + ordered
    filtered = []
    for co in companies:
        filtered.append({col: co.get(col, '') for col in ordered})
    return filtered, ordered

# ── Excel builder ─────────────────────────────────────────────────────────────
def build_excel(companies, columns, query, filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Companies'

    hdr_fill = PatternFill('solid', fgColor='1A1A2E')
    hdr_font = Font(bold=True, color='FFFFFF', size=11)
    alt_fill = PatternFill('solid', fgColor='F0F2F5')
    wht_fill = PatternFill('solid', fgColor='FFFFFF')
    thin = Side(style='thin', color='D0D5DD')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Header row
    for ci, col in enumerate(columns, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = bdr
    ws.row_dimensions[1].height = 32

    # Data rows
    wrap_cols = {'Description', 'Address', 'Social Media'}
    for ri, co in enumerate(companies, 2):
        fill = alt_fill if ri % 2 == 0 else wht_fill
        for ci, col in enumerate(columns, 1):
            val = co.get(col, '')
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = fill
            c.alignment = Alignment(vertical='center', wrap_text=(col in wrap_cols))
            c.border = bdr
            c.font = Font(size=10)
            if col == 'Website' and str(val).startswith('http'):
                c.hyperlink = val
                c.font = Font(size=10, color='0563C1', underline='single')
            if col == 'Google Maps URL' and str(val).startswith('http'):
                c.hyperlink = val
                c.font = Font(size=10, color='0563C1', underline='single')
        ws.row_dimensions[ri].height = 20

    # Summary section
    sr = len(companies) + 3
    summary = [
        ('SUMMARY',          None),
        ('Total companies:',  len(companies)),
        ('With website:',     sum(1 for c in companies if c.get('Website'))),
        ('With email:',       sum(1 for c in companies if c.get('Email'))),
        ('With phone:',       sum(1 for c in companies if c.get('Phone'))),
        ('Search query:',     query),
    ]
    for offset, (label, val) in enumerate(summary):
        ws.cell(row=sr+offset, column=1, value=label).font = Font(
            bold=True, size=11 if label == 'SUMMARY' else 10)
        if val is not None:
            ws.cell(row=sr+offset, column=2, value=val).font = Font(size=10)

    # Column widths
    widths = {
        'Business Name': 28, 'Category': 18, 'Phone': 17, 'Email': 32,
        'Website': 32, 'Address': 36, 'Rating': 8, 'Reviews Count': 12,
        'Description': 42, 'Social Media': 34, 'Google Maps URL': 36,
    }
    for ci, col in enumerate(columns, 1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(col, 20)

    ws.auto_filter.ref = f'A1:{get_column_letter(len(columns))}1'
    ws.freeze_panes = 'A2'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── Background job runner ─────────────────────────────────────────────────────
def run_job(job_id, query, max_results, filename, selected_fields):
    try:
        companies = scrape_google_maps(query, max_results, job_id)
        jobs[job_id]['status'] = 'Building Excel file...'

        filtered, columns = filter_columns(companies, selected_fields)
        buf = build_excel(filtered, columns, query, filename)

        jobs[job_id]['result']       = buf.getvalue()
        jobs[job_id]['count']        = len(filtered)
        jobs[job_id]['with_website'] = sum(1 for c in companies if c.get('Website'))
        jobs[job_id]['with_email']   = sum(1 for c in companies if c.get('Email'))
        jobs[job_id]['status']       = 'Done'
        jobs[job_id]['done']         = True
    except Exception as e:
        jobs[job_id]['status'] = f'Error: {e}'
        jobs[job_id]['error']  = str(e)
        jobs[job_id]['done']   = True

# ── Flask routes ──────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/start', methods=['POST'])
def start():
    d = request.json
    country         = d.get('country', '').strip()
    state           = d.get('state', '').strip()
    city            = d.get('city', '').strip()
    niche           = d.get('niche', '').strip()
    keywords        = d.get('keywords', '').strip()
    max_res         = min(int(d.get('max_results', 20)), 100)
    filename        = d.get('filename', 'companies').strip() or 'companies'
    selected_fields = d.get('fields', list(FIELD_MAP.keys()))  # list of field ids

    # ── Build a precise location-anchored query ───────────────────────────────
    # Format: "niche near city, state, country"
    # "near" keyword forces Google Maps to prioritize the location
    location_parts = [p for p in [city, state, country] if p]
    location_str   = ', '.join(location_parts)

    if niche and location_str:
        query = f'{niche} near {location_str}'
    elif niche:
        query = niche
    else:
        query = location_str

    if keywords:
        query = f'{keywords} {query}'

    if not query.strip():
        return jsonify({'error': 'Please fill in at least a niche and location.'}), 400

    jid = str(uuid.uuid4())
    jobs[jid] = {
        'status': 'Queued', 'progress': 0, 'total': max_res,
        'done': False, 'error': None, 'result': None,
        'query': query, 'filename': filename, 'count': 0,
        'with_website': 0, 'with_email': 0,
    }
    threading.Thread(
        target=run_job,
        args=(jid, query, max_res, filename, selected_fields),
        daemon=True
    ).start()
    return jsonify({'job_id': jid, 'query': query})

@app.route('/status/<jid>')
def status(jid):
    job = jobs.get(jid)
    if not job:
        return jsonify({'error': 'Job not found'}), 404
    return jsonify({
        'status':       job['status'],
        'progress':     job['progress'],
        'total':        job['total'],
        'done':         job['done'],
        'error':        job['error'],
        'count':        job['count'],
        'with_website': job.get('with_website', 0),
        'with_email':   job.get('with_email', 0),
    })

@app.route('/download/<jid>')
def download(jid):
    job = jobs.get(jid)
    if not job or not job.get('result'):
        return 'Not ready', 404
    return send_file(
        io.BytesIO(job['result']),
        as_attachment=True,
        download_name=job.get('filename', 'companies') + '.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )

if __name__ == '__main__':
    print("Checking Playwright browser install...")
    ensure_browser()
    print("\nLeadScraper is running!")
    print("Open your browser → http://localhost:5055\n")
    app.run(debug=False, port=5055, threaded=True)
