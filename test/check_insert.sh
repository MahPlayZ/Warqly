#!/bin/bash
# The three inserts, each saved, then the saved files read for what they actually wrote.
cd "$(dirname "$0")/.."
pkill -f upload_server
PORT=$(python3 -c "import socket;s=socket.socket();s.bind(('127.0.0.1',0));print(s.getsockname()[1]);s.close()")
python3 test/upload_server.py web/dist $PORT /tmp/insert.docx >/tmp/srv-insert.log 2>&1 &
sleep 2.5
rm -f test/out/insert-*.docx
google-chrome --headless=new --no-sandbox --disable-gpu --virtual-time-budget=60000 --dump-dom \
  "http://127.0.0.1:$PORT/?open=fixtures/long-heading.docx&autotest=insert" 2>/dev/null > /tmp/insert.html
python3 - <<'PY'
import html, re, os, zipfile
s = open('/tmp/insert.html', encoding='utf-8', errors='replace').read()
m = re.search(r'data-insert="(.*?)"', s, re.S)
print('hook:', html.unescape(m.group(1))[:500] if m else 'MISSING')
for name in ['insert-1-pagebreak.docx', 'insert-2-date.docx', 'insert-3-rule.docx']:
    path = os.path.join('test/out', name)
    if not os.path.exists(path):
        print(name, '-> not saved')
        continue
    xml = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    breaks = len(re.findall(r'<w:br w:type="page"/>', xml))
    borders = len(re.findall(r'<w:pBdr>', xml))
    bottom = len(re.findall(r'<w:bottom ', xml))
    instr = re.findall(r'<w:instrText[^>]*>([^<]*)</w:instrText>', xml)
    date_fields = [i for i in instr if 'DATE' in i.upper()]
    texts = re.findall(r'<w:t[^>]*>([^<]*)</w:t>', xml)
    dated = [t for t in texts if re.search(r'202\d', t)]
    print(f'{name}: page breaks={breaks} pBdr={borders} bottom={bottom} DATE fields={date_fields} date-like text={dated[:2]}')
PY
