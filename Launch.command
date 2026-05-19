#!/bin/bash
cd "$(dirname "$0")"

echo "========================================="
echo "   Starting Docx to HTML Converter       "
echo "========================================="
echo ""

# 1. Install uv automatically on their Mac if they don't have it
if ! command -v uv &> /dev/null; then
    echo "Setting up underlying engine (uv)..."
    curl -LsSf https://astral.sh/uv/install.sh | sh
    # Load uv into the current terminal session path
    source $HOME/.local/bin/env
fi

echo "Launching application window..."
echo "Please wait a moment while the environment loads..."
echo ""

# 2. Use uv to manage the venv and launch the app in one isolated line
uv run --with docx-python --with gooey python3 main.py

# Prevent the terminal window from closing instantly if something fails
echo ""
echo "========================================="
echo "Process finished. Press Enter to close."
echo "========================================="
read