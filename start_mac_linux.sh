#!/bin/bash
echo "=========================================="
echo "  LeadScraper - Company Data Scraper"
echo "=========================================="
echo ""

# Check Python
if ! command -v python3 &>/dev/null; then
    echo "ERROR: Python 3 is not installed."
    echo "Install it from https://python.org"
    exit 1
fi

echo "Checking dependencies..."
pip3 install flask requests beautifulsoup4 openpyxl playwright -q
python3 -m playwright install chromium --quiet

echo ""
echo "Starting LeadScraper..."
echo ""
echo "=========================================="
echo " Open your browser and go to:"
echo " http://localhost:5055"
echo "=========================================="
echo ""
echo "(Press Ctrl+C to stop the app)"
echo ""

# Try to auto-open browser
sleep 2 &
(sleep 2 && open "http://localhost:5055" 2>/dev/null || xdg-open "http://localhost:5055" 2>/dev/null) &

python3 app.py
