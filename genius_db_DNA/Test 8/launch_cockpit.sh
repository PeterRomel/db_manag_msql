#!/usr/bin/env bash
# ==================================================================================================
# GENIUS ERP COCKPIT - STANDALONE DESKTOP APPLICATION LAUNCHER
# ==================================================================================================

PROJECT_DIR="/home/peter/repos/db_manag_msql"
VENV_DIR="$PROJECT_DIR/.venv"
PORT=8501
URL="http://localhost:$PORT"

# 1. Clean up any previous hanging instances on port 8501
if command -v fuser > /dev/null 2>&1; then
    fuser -k ${PORT}/tcp > /dev/null 2>&1
fi

# 2. Navigate to project root
cd "$PROJECT_DIR" || exit 1

# 3. Activate the virtual environment
source "$VENV_DIR/bin/activate"

# 4. Launch Streamlit in headless background mode
streamlit run app_genius_cockpit.py \
    --server.headless=true \
    --server.port=$PORT \
    --browser.gatherUsageStats=false \
    > /dev/null 2>&1 &

STREAMLIT_PID=$!

# 5. Define cleanup trap: shuts down Streamlit when Chrome closes
cleanup() {
    kill -9 "$STREAMLIT_PID" > /dev/null 2>&1
    if command -v fuser > /dev/null 2>&1; then
        fuser -k ${PORT}/tcp > /dev/null 2>&1
    fi
    exit 0
}
trap cleanup EXIT INT TERM

# 6. Wait until Streamlit is responding (up to 10 seconds)
for i in {1..30}; do
    if curl -s "$URL" > /dev/null 2>&1; then
        break
    fi
    sleep 0.3
done

# 7. Locate Chrome or Chromium executable
CHROME_BIN=""
for bin in google-chrome google-chrome-stable chromium-browser chromium; do
    if command -v "$bin" > /dev/null 2>&1; then
        CHROME_BIN="$bin"
        break
    fi
done

# 8. Launch in Standalone App Window Mode
PROFILE_DIR="/tmp/genius_cockpit_standalone_profile"
if [ -n "$CHROME_BIN" ]; then
    # --app creates a windowed application without tabs/URL bar
    # --user-data-dir ensures the process stays bound to this script
    "$CHROME_BIN" \
        --app="$URL" \
        --user-data-dir="$PROFILE_DIR" \
        --window-size=1400,900 \
        > /dev/null 2>&1
else
    # Fallback if Chrome is not found
    xdg-open "$URL"
    wait "$STREAMLIT_PID"
fi

# Script exits here automatically when the Chrome window is closed