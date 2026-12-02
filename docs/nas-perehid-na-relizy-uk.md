# Synology: перехід наявної установки на релізи з GitHub і оновлення з веб-інтерфейсу

Стосується установки в `/volume1/docker/ePDM-uk` (проєкт Compose `epdm`, образ api збирався
локально через `docker-compose.uk.yml`, дані — `/volume1/ePDM-data`, порт 5055).
Після переходу сервер працює з образів `ghcr.io/yuriyb80/epdm-api` / `epdm-postgres`, а
оновлюється кнопкою **Налаштування → Оновлення**.

Передумова: на GitHub уже опубліковано перший реліз (v1.0.0), а пакети `epdm-api` і
`epdm-postgres` у github.com/yuriyb80?tab=packages мають видимість **Public**.

1. **Резервна копія.** У ePDM: Налаштування → Сховище файлів → «Завантажити резервну копію».
2. **Файли.** У `/volume1/docker/ePDM-uk` замініть `docker-compose.yml` і `docker-compose.nas.yml`
   файлами з релізу; `docker-compose.uk.yml` більше не потрібен (видаліть його).
3. **`.env`** (редагуйте через SSH, `sudo vi .env`) — залиште `PDM_DB_PASSWORD`, `PDM_HOST_PORT=5055`
   і ту саму `COMPOSE_PROJECT_NAME`, що була (інакше Docker створить нову порожню базу), і допишіть:
   ```
   EPDM_UPDATE_TOKEN=<довгий випадковий рядок>
   COMPOSE_FILE=docker-compose.yml:docker-compose.nas.yml
   ```
4. **Запуск:**
   ```
   cd /volume1/docker/ePDM-uk
   sudo docker compose pull
   sudo docker compose up -d
   sudo docker compose ps        # postgres, api, watchtower — running
   ```
   Postgres переходить з образу `pawelcel/easypdm-postgres` на `yuriyb80/epdm-postgres` — це той
   самий PostgreSQL 18, том бази зберігається.
5. **Перевірка.** Відкрийте ePDM → Налаштування → Оновлення: «Встановлена версія» = 1.0.0, «Останній
   реліз» = 1.0.0, «Встановлено найновішу версію».

Далі кожен новий реліз з'являється на цій сторінці; «Оновити» робить копію в
`/volume1/ePDM-data/backups/pdm-preupdate-backup-*.zip` і перезапускає api з новою версією.

Якщо щось пішло не так: `sudo docker compose logs api watchtower --tail 100`. Повернутися до
попередньої версії: у `docker-compose.yml` замініть `epdm-api:latest` на `epdm-api:<версія>` і
`sudo docker compose up -d`.
