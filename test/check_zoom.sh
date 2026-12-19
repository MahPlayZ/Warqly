#!/bin/bash
# Zoom: the page-width fit at start, a fixed scale chosen once, and a fresh run coming back at it.
# The two chrome runs share one profile so localStorage carries over, which is the whole point.
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/zoom.docx >/tmp/srv-zoom.log 2>&1 &
sleep 2.5
PROFILE=/tmp/warqly-zoom-profile
rm -rf "$PROFILE"

echo "--- run A: what a first run starts at, then choose 150%"
google-chrome --headless=new --no-sandbox --disable-gpu --user-data-dir="$PROFILE" \
  --virtual-time-budget=45000 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=zoomsave" 2>/dev/null > /tmp/zoom-a.html
python3 - <<'PY'
import html, re
s = open('/tmp/zoom-a.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-zoomtest="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY

echo "--- run B: a fresh run with the same profile"
google-chrome --headless=new --no-sandbox --disable-gpu --user-data-dir="$PROFILE" \
  --virtual-time-budget=45000 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=zoomrestore" 2>/dev/null > /tmp/zoom-b.html
python3 - <<'PY'
import html, re
s = open('/tmp/zoom-b.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-zoomrestore="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY
