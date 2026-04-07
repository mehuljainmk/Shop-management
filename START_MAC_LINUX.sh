#!/bin/bash
echo ""
echo "╔══════════════════════════════════════════╗"
echo "║   ShopMaster Pro  —  VAT @ 13%           ║"
echo "║   Pure Python  —  No database needed     ║"
echo "╚══════════════════════════════════════════╝"
echo ""

if ! command -v python3 &>/dev/null; then
    echo "ERROR: Python 3 not found."
    echo "Download from: https://python.org"
    exit 1
fi

if [ ! -f ".deps_ok" ]; then
    echo "Installing openpyxl (only needed once)..."
    pip3 install openpyxl
    touch .deps_ok
    echo ""
fi

echo "Data saved in: ./data/"
echo "Excel files:   ./data/excel/"
echo ""
echo "Open browser at: http://localhost:8000"
echo "Press Ctrl+C to stop."
echo ""
python3 app.py
