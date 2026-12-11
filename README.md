<p align="center"></p>

# ePDM — PDM для CAD-даних

Сервер і веб-інтерфейс для деталей, збірок, креслень і специфікацій, плюс надбудова й макроси
SolidWorks (`solidworks/`). Інтерфейс — українською (і англійською). Базується на
[EasyPDM](https://github.com/pawelcel/EasyPDM) 0.9.8 (MIT).

- Повний опис можливостей — [README.uk.md](README.uk.md) · English — [README.en.md](README.en.md)
- Адміністрування й API — [TECHNICAL.uk.md](TECHNICAL.uk.md)
- Надбудова SolidWorks — [solidworks/UPDATE-uk.md](solidworks/UPDATE-uk.md)
- Зміни — [CHANGELOG.md](CHANGELOG.md)

## Встановлення (Docker)

1. Завантажте з [останнього релізу](https://github.com/yuriyb80/ePDM/releases/latest)
   `docker-compose.yml`, `.env.example` (і для Synology — `docker-compose.nas.yml`) в одну папку.
2. Скопіюйте `.env.example` у `.env`, задайте `PDM_DB_PASSWORD`, за потреби `PDM_HOST_PORT`.
3. `docker compose pull && docker compose up -d`, відкрийте `http://<сервер>:<порт>`,
   увійдіть як `admin` / `admin` і змініть пароль.

## Оновлення

З v1.0.1 — лише через SSH (сторінки «Оновлення» у вебі більше немає):

1. Резервна копія: Налаштування → Сховище файлів → «Резервна копія».
2. На сервері, у каталозі з `docker-compose.yml`:
   `docker compose pull && docker compose up -d` — міграції бази застосовуються при старті.
3. Перевірка: версія у шапці веб-інтерфейсу (або `GET /api/system/version`).

Надбудову SolidWorks кожен конструктор оновлює на своєму комп'ютері з пакета
`ePDM_SolidWorks_Addin_vX.Y.Z.zip` зі сторінки релізу на GitHub.

## Випуск нової версії

1. Допишіть у `CHANGELOG.md` розділ `## [X.Y.Z] - РРРР-ММ-ДД`.
2. Якщо змінювалися макроси — скомпілюйте в SolidWorks `EasyPDMUpload.swp` / `EasyPDMDownload.swp`
   і покладіть їх у `solidworks/`.
3. `git tag vX.Y.Z && git push origin vX.Y.Z` — GitHub Actions збере образи, пакет надбудови й
   опублікує реліз; сервери оновлюються через SSH (див. «Оновлення»).
