#!/bin/bash
# Page width at three window widths, plus a resize while the program is running.
# The page must sit inside the visible pane at every size: left edge not negative, right edge
# inside the scroller, and the width following the window instead of a fixed surface.
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/zoomfit.docx >/tmp/srv-zoomfit.log 2>&1 &
sleep 2.5

for W in 900 1280 1600; do
  google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
    --virtual-time-budget=45000 --window-size="$W,820" --dump-dom \
    "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=zoomgeom" 2>/dev/null > /tmp/zg-$W.html
  python3 - "$W" <<'PY'
import html, re, sys
s = open(f'/tmp/zg-{sys.argv[1]}.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-zoomgeom="(.*?)"', s, re.S)
print('window', sys.argv[1], '->', html.unescape(m.group(1)) if m else 'MISSING')
PY
done

echo "--- resize while running: 1280 window, pane squeezed to 900 then opened to 1600"
google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
  --virtual-time-budget=45000 --window-size=1280,820 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=zoomfit" 2>/dev/null > /tmp/zf.html
python3 - <<'PY'
import html, re
s = open('/tmp/zf.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-zoomfit="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY
