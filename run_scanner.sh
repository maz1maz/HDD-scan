#!/bin/bash
clear
echo "=========================================================="
echo "       Starting Media Archiver Pro (v1.0)..."
echo "=========================================================="
echo ""
python3 media_archiver_pro.py
if [ $? -ne 0 ]; then
    echo ""
    echo "[x] Something went wrong. Make sure Python 3 is installed!"
    read -p "Press Enter to exit..."
fi
