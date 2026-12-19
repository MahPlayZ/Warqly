#!/bin/bash
# Contents on a document with no headings: it must say so and leave the file untouched.
# The control run (noop=1) skips the click, so a difference between the two is the click's doing.
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/tocempty.docx >/tmp/srv-tocempty.log 2>&1 &
sleep 2.5
for MODE in "autotest=tocempty&noop=1" "autotest=tocempty"; do
  google-chrome --headless=new --no-sandbox --disable-gpu --virtual-time-budget=45000 --dump-dom \
    "http://127.0.0.1:$PORT/?open=fixtures/ar-report-real.docx&$MODE" 2>/dev/null > /tmp/tocempty.html
  python3 - "$MODE" <<'PY'
import html, re, sys
s = open('/tmp/tocempty.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-tocempty="(.*?)"', s, re.S)
print(sys.argv[1], '->', html.unescape(m.group(1)) if m else 'MISSING')
PY
done
