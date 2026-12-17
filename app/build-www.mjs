// Готовит app/www/index.html из общего index.html (тот же интерфейс, что в Telegram и на сайте).
// Отличия для приложения: не грузим скрипт Telegram, растягиваем страницу под «чёлку» iPhone.
// Запуск из папки app: node build-www.mjs   (или npm run sync — заодно обновит iOS-проект)
import { readFileSync, writeFileSync, mkdirSync, copyFileSync, existsSync } from 'node:fs';

let html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const swap = (from, to) => {
  if (!html.includes(from)) throw new Error('Не нашёл в index.html: ' + from);
  html = html.replace(from, to);
};
swap('<script src="https://telegram.org/js/telegram-web-app.js"></script>', '<!-- iPhone-приложение: скрипт Telegram не нужен -->');
swap('user-scalable=no">', 'user-scalable=no, viewport-fit=cover">');
swap('</head>', `  <style>
    /* iPhone-приложение: отступы под «чёлку» и полоску «Домой» */
    body { padding-top: calc(env(safe-area-inset-top) + 0.75rem) !important; }
    #stress-footer { padding-bottom: calc(env(safe-area-inset-bottom) + 0.75rem) !important; }
    #ref-reader > div { padding-top: env(safe-area-inset-top); }
    html, body { overscroll-behavior: none; -webkit-tap-highlight-color: transparent; }
  </style>
</head>`);
mkdirSync(new URL('./www/', import.meta.url), { recursive: true });
writeFileSync(new URL('./www/index.html', import.meta.url), html);
// Копия справочника в сборке: работает без сети с первого запуска, дальше обновляется с сайта
const ref = new URL('../reference/reference.json', import.meta.url);
if (existsSync(ref)) {
  mkdirSync(new URL('./www/reference/', import.meta.url), { recursive: true });
  copyFileSync(ref, new URL('./www/reference/reference.json', import.meta.url));
}
console.log('app/www готов' + (existsSync(ref) ? ' (со справочником)' : ''));
