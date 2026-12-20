#!/bin/bash
# Reading mode: the tools go away, and the place the reader stopped comes back.
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/reading.docx >/tmp/srv-reading.log 2>&1 &
sleep 2.5
rm -rf /tmp/warqly-reading-profile
google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
  --user-data-dir=/tmp/warqly-reading-profile --virtual-time-budget=60000 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=reading" 2>/dev/null > /tmp/reading.html
python3 - <<'PY'
import html, re
s = open('/tmp/reading.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-reading="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY
