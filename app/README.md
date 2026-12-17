# iPhone-приложение More & Zero

Оболочка [Capacitor](https://capacitorjs.com) над общим `index.html`: тот же интерфейс, что в Telegram и на сайте, данные — те же Google Таблицы и Apps Script. Вход — по коду от бота (см. `docs/BRIEF.md`).

## Собрать и поставить на свой iPhone (Mac)

Нужно: Mac с Xcode (App Store), Node.js 24+ (nodejs.org), iPhone с кабелем.

```bash
cd app
npm install
npm run sync          # копирует index.html в www/ и обновляет ios/
npx cap open ios      # откроет проект в Xcode
```

В Xcode: слева «App» → вкладка «Signing & Capabilities» → Team: ваш Apple ID (Personal Team). Сверху выбрать подключённый iPhone → ▶.
На iPhone один раз: Настройки → Конфиденциальность и безопасность → Режим разработчика → Вкл; после установки: Настройки → Основные → VPN и управление устройством → доверять разработчику.

С бесплатным Apple ID сборка работает 7 дней и без push-уведомлений; потом снова ▶ из Xcode.
Если Xcode пишет, что идентификатор `com.kitai92.morezero` занят, поменяйте Bundle Identifier на любой свой (например, добавьте `.ilya`).

## Что откуда

- `build-www.mjs` — делает `www/index.html` из `../index.html`: убирает скрипт Telegram, добавляет отступы под «чёлку».
- `ios/` — проект Xcode (Swift Package Manager, без CocoaPods). Иконка — `ios/App/App/Assets.xcassets/AppIcon.appiconset`.
- После правок `index.html` — снова `npm run sync` и ▶ в Xcode.
