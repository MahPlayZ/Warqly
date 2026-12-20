#!/bin/bash
# Reading mode: the tools go away, the place the reader stopped comes back - including on a cold
# start where the document arrives from the shell's startup reply rather than from the query
# string, which is the path that lost the place in 0.8.2 and 0.8.3.
#
# The page carries a stand-in for the desktop shell, inert unless shelltest=1: it answers the
# startup call with the fixture, 400 ms late, exactly as the packaged program does.
#
# Runs on a long document and on a short one, because a short document is where a restore clamps
# to the end of the page, and a clamp must never be saved over the stored place.
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/reading.docx >/tmp/srv-reading.log 2>&1 &
sleep 2.5

run_pair () {
  FILE="$1"
  PROFILE="/tmp/warqly-reading-$2"
  rm -rf "$PROFILE"
  URL="http://127.0.0.1:$PORT/?shelltest=1&shellfile=fixtures/$FILE"
  echo "--- $FILE run A: document from the shell, read, stop, leave and come back"
  google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
    --user-data-dir="$PROFILE" --virtual-time-budget=60000 --dump-dom \
    "$URL&autotest=reading" 2>/dev/null > /tmp/reading-a.html
  python3 - <<'PY'
import html, re
s = open('/tmp/reading-a.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-reading="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY
  echo "--- $FILE run B: cold start, same profile, reading mode remembered"
  google-chrome --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
    --user-data-dir="$PROFILE" --virtual-time-budget=60000 --dump-dom \
    "$URL&autotest=readingcold" 2>/dev/null > /tmp/reading-b.html
  python3 - <<'PY'
import html, re
s = open('/tmp/reading-b.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-readingcold="(.*?)"', s, re.S)
print(html.unescape(m.group(1)) if m else 'MISSING')
PY
}

run_pair long-heading.docx long
run_pair two-sections.docx short
