# 🔍 LeadScraper — Company Data Scraper

Scrapes Google Maps for businesses by location & niche, visits their websites to find emails and social links, and exports everything to a formatted Excel file.

---

## ✅ What you need

- **Python 3.8 or newer** — download from https://python.org
- Internet connection
- That's it!

---

## 🚀 How to start (super easy)

### Windows
1. Double-click `START_WINDOWS.bat`
2. Wait for it to say "Starting LeadScraper..."
3. Open your browser → go to **http://localhost:5055**
4. Fill in your search details and click **Start Scraping**

### Mac / Linux
1. Open Terminal in this folder
2. Run: `chmod +x start_mac_linux.sh && ./start_mac_linux.sh`
3. Browser will auto-open at **http://localhost:5055**

---

## 📋 How to use

1. **Country / City** — where to search (e.g. Pakistan, Lahore)
2. **Niche** — what type of business (e.g. Digital marketing agency)
3. **Keywords** — optional extra filters (e.g. B2B, wholesale)
4. **Max companies** — how many results (more = takes longer)
5. **Excel file name** — what to name the downloaded file
6. Click **Start Scraping** — watch the progress bar
7. Click **Download Excel** when done

---

## 📊 Data collected

- Business name
- Phone number
- Email address (from website)
- Website URL
- Full address
- Google rating & reviews count
- Business category
- Description (from website meta)
- Social media links (from website)
- Google Maps URL

---

## ⏱️ How long does it take? (~Max)

| Companies | Approx. time |
|-----------|-------------|
| 10        | ~2 minutes  |
| 20        | ~4 minutes  |
| 50        | ~10 minutes |
| 100       | ~20 minutes |

---

## ❓ Troubleshooting

**"Python not found"** → Install Python from https://python.org (check "Add to PATH" during install)

**Browser stays blank** → Wait 30 seconds for dependencies to install, then refresh

**Few emails found** → Not all websites list emails publicly. This is normal.

**Slow scraping** → Google Maps has rate limits. The scraper respects these automatically.

---

## ⚠️ Important notes

- Only scrapes publicly available information
- Respect Google's terms of service — don't run too many times in a row
- For best results, use specific niche + city combinations
- Emails are extracted from company websites, not Google Maps

---

## 📁 Files in this folder

```
scraper/
├── app.py              ← Main Python app
├── templates/
│   └── index.html      ← Web interface
├── START_WINDOWS.bat   ← Windows launcher
├── start_mac_linux.sh  ← Mac/Linux launcher
└── README.md           ← This file
```
