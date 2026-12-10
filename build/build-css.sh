#!/usr/bin/env bash
# Пересобирает стили Tailwind и вшивает их в index.html между маркерами TW-CSS.
# Запускать из корня репозитория после правок разметки: bash build/build-css.sh
set -euo pipefail
npx -y tailwindcss@3 -c build/tailwind.config.js -i build/tailwind.in.css -o build/.tw.css --minify
python3 - <<'PY'
import re
p = 'index.html'
s = open(p, encoding='utf-8').read()
css = open('build/.tw.css', encoding='utf-8').read().strip()
s, n = re.subn(r'(<style id="tw-css">/\* TW-CSS:start \*/).*?(/\* TW-CSS:end \*/</style>)',
               lambda m: m.group(1) + css + m.group(2), s, flags=re.S)
assert n == 1, 'маркеры TW-CSS не найдены'
open(p, 'w', encoding='utf-8').write(s)
print('index.html: стили обновлены')
PY
rm -f build/.tw.css
