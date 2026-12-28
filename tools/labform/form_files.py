# 프로그램에 든 양식 그대로 폴더에 꺼냄 (묶음 ZIP 의 기록부 폴더): python3 -I form_files.py <시험기록부.html> <폴더>
import sys, re, json, base64, os
s = open(sys.argv[1], encoding='utf8').read(); F = json.loads(re.search(r'^const FILES = (\{.*?\});', s, re.M).group(1))
for f, d in F.items(): open(os.path.join(sys.argv[2], f), 'wb').write(base64.b64decode(d))
print('양식', len(F))
