<p align="center"><img src="EasyPDM.Web/public/favicon.svg" alt="ePDM" width="96"></p>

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
2. Скопіюйте `.env.example` у `.env`, задайте `PDM_DB_PASSWORD` і `EPDM_UPDATE_TOKEN`
   (будь-який довгий випадковий рядок), за потреби `PDM_HOST_PORT`.
3. `docker compose pull && docker compose up -d`, відкрийте `http://<сервер>:<порт>`,
   увійдіть як `admin` / `admin` і змініть пароль.

## Оновлення

**Налаштування → Оновлення** (адміністратор): видно встановлену й останню версію та що
змінилося. Кнопка **«Оновити»** робить резервну копію бази й файлів (`/data/backups`), після чого
сервіс `watchtower` з `docker-compose.yml` завантажує новий образ `ghcr.io/yuriyb80/epdm-api`
і перезапускає сервер; міграції бази застосовуються автоматично. Вручну — те саме:
`docker compose pull && docker compose up -d`.

Надбудову SolidWorks кожен конструктор оновлює на своєму комп'ютері з пакета
`ePDM_SolidWorks_Addin_vX.Y.Z.zip` (посилання є на сторінці «Оновлення»).

## Випуск нової версії

1. Допишіть у `CHANGELOG.md` розділ `## [X.Y.Z] - РРРР-ММ-ДД`.
2. Якщо змінювалися макроси — скомпілюйте в SolidWorks `EasyPDMUpload.swp` / `EasyPDMDownload.swp`
   і покладіть їх у `solidworks/`.
3. `git tag vX.Y.Z && git push origin vX.Y.Z` — GitHub Actions збере образи, пакет надбудови й
   опублікує реліз; встановлені сервери побачать його на сторінці «Оновлення».
