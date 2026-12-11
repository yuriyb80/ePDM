# Synology: перехід наявної установки на релізи з GitHub і оновлення через SSH

Стосується установки в `/volume1/docker/ePDM-uk` (проєкт Compose `epdm`, образ api збирався
локально через `docker-compose.uk.yml`, дані — `/volume1/ePDM-data`, порт 5055).
Після переходу сервер працює з образів `ghcr.io/yuriyb80/epdm-api` / `epdm-postgres`, а
оновлюється через SSH (`docker compose pull && docker compose up -d`). З v1.0.1 сторінки
«Оновлення» і сервісу Watchtower немає.

Передумова: на GitHub уже опубліковано перший реліз (v1.0.0), а пакети `epdm-api` і
`epdm-postgres` у github.com/yuriyb80?tab=packages мають видимість **Public**.

1. **Резервна копія.** У ePDM: Налаштування → Сховище файлів → «Завантажити резервну копію».
2. **Файли.** У `/volume1/docker/ePDM-uk` замініть `docker-compose.yml` і `docker-compose.nas.yml`
   файлами з релізу; `docker-compose.uk.yml` більше не потрібен (видаліть його).
3. **`.env`** (редагуйте через SSH, `sudo vi .env`) — залиште `PDM_DB_PASSWORD`, `PDM_HOST_PORT=5055`
   і ту саму `COMPOSE_PROJECT_NAME`, що була (інакше Docker створить нову порожню базу), і допишіть:
   ```
   COMPOSE_FILE=docker-compose.yml:docker-compose.nas.yml
   ```
   (`EPDM_UPDATE_TOKEN`, якщо лишився від v1.0.0, більше не використовується — можна видалити.)
4. **Запуск:**
   ```
   cd /volume1/docker/ePDM-uk
   sudo docker compose pull
   sudo docker compose up -d
   sudo docker compose up -d --remove-orphans   # прибирає контейнер watchtower від v1.0.0
   sudo docker compose ps        # postgres, api — running
   ```
   Postgres переходить з образу `pawelcel/easypdm-postgres` на `yuriyb80/epdm-postgres` — це той
   самий PostgreSQL 18, том бази зберігається.
5. **Перевірка.** Версія у шапці ePDM (поруч із назвою) = версії релізу.

**Кожне наступне оновлення:** резервна копія (крок 1), потім через SSH:
```
cd /volume1/docker/ePDM-uk
sudo docker compose pull
sudo docker compose up -d
```

Якщо щось пішло не так: `sudo docker compose logs api --tail 100`. Повернутися до
попередньої версії: у `docker-compose.yml` замініть `epdm-api:latest` на `epdm-api:<версія>` і
`sudo docker compose up -d`.
