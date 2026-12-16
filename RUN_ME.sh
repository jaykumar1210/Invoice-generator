#!/bin/bash
# CUTA Invoice Generator 2026 - Easy Launcher for Mac/Linux
# Double-click this file or run: ./run_cuta_invoice_generator.sh

cd -- "$(dirname -- "$0")" || exit 1

echo "================================================"
echo "CUTA Invoice Generator 2026"
echo "3% Increase on Membership Dues Only"
echo "Province-Based Tax Calculation"
echo "================================================"
echo ""
echo "Starting CUTA invoice generator..."
echo ""

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo "ERROR: Python 3 is not installed"
    echo "Please install Python 3.8 or higher"
    echo ""
    exit 1
fi

echo "Python found!"
python3 --version
echo ""

# Check if required packages are installed
python3 -c "import openpyxl, reportlab" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "Installing required packages..."
    python3 -m pip install openpyxl reportlab || exit 1
    echo ""
fi

echo "Launching CUTA Invoice Generator..."
echo ""

# Run the CUTA GUI application
python3 cuta_invoice_generator_gui.py

if [ $? -ne 0 ]; then
    echo ""
    echo "ERROR: Application failed to start"
    echo "Check the error messages above"
    echo ""
    read -p "Press enter to exit..."
fi
