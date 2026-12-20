#!/bin/bash
# Reading mode: the tools go away, the place the reader stopped comes back, and it comes back on
# a cold start too - which is the case that was broken in 0.8.2 (the restore ran before the page
# had laid out, clamped, and then saved the clamp over the real place).
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/reading.docx >/tmp/srv-reading.log 2>&1 &
sleep 2.5
PROFILE=/tmp/warqly-reading-profile
rm -rf "$PROFILE"

echo "--- run A: in one session, read, stop at 4200, leave and come back"
google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
  --user-data-dir="$PROFILE" --virtual-time-budget=60000 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=reading" 2>/dev/null > /tmp/reading-a.html
python3 - <<'PY'
import html, re
s = open('/tmp/reading-a.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-reading="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY

echo "--- run B: cold start, same profile, reading mode remembered"
google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
  --user-data-dir="$PROFILE" --virtual-time-budget=60000 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=readingcold" 2>/dev/null > /tmp/reading-b.html
python3 - <<'PY'
import html, re
s = open('/tmp/reading-b.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-readingcold="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY
