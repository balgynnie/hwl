# Builds the dictionary in src/i18n.js.html from Переводы.txt (lines "English | Русский | Қазақша").
# Run after every edit of the txt:  python3 tools/gen_i18n.py
import re, json, os
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
lines = open(os.path.join(root, 'Переводы.txt'), encoding='utf-8').read().split('\n')
VARIANT = {'Arrived (письмо: «Arrived 12 Dec 2025»)': 'Arrived#letter', 'Read (кнопка у письма)': 'Read#letter', 'Undo  (на галочке: «Undo Diary»)': 'Undo#tick', 'May (полное)': 'May#full', 'Payment (поле)': 'Payment#field'}
D = {}
started = False
for l in lines:
    if l.startswith('====='): started = True
    if not started: continue
    if l.startswith('=====') and 'НА ПРОВЕРКУ' in l: break   # lines below wait for her yes
    if l.count(' | ') < 2: continue
    en, ru, kz = [x.strip() for x in l.split(' | ', 2)]
    kz = kz.split('##')[0].strip(); ru = ru.split('##')[0].strip()
    raw = l.split(' | ')[0].rstrip()
    if raw in VARIANT: key = VARIANT[raw]
    else: key = re.sub(r'\s*\([^)]*[а-яА-ЯёЁ][^)]*\)', '', en).strip()
    if '...' in kz or '(бір жолға' in kz: continue   # phrases with a number or date are built in code
    if key in D: continue
    D[key] = [ru, kz]
p = os.path.join(root, 'src', 'i18n.js.html')
s = open(p, encoding='utf-8').read()
s = re.sub(r'/\*DICT\*/.*?/\*END\*/', lambda m: '/*DICT*/var D = ' + json.dumps(D, ensure_ascii=False, separators=(',', ':')) + ';/*END*/', s, flags=re.S)
open(p, 'w', encoding='utf-8').write(s)
print(len(D), 'texts')
