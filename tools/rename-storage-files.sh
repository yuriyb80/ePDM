#!/usr/bin/env bash
# ePDM-uk: одноразове перейменування вже наявних файлів сховища з GUID-назв на читабельні.
#
# Нові файли сервер ePDM-uk і так кладе під оригінальними назвами (EasyPDM.Api/ReadableStorage.cs).
# Цей скрипт доводить до того самого вигляду файли, завантажені раніше:
#   storage/<проєкт>/<guid>.ext                   -> storage/<проєкт>/<назва файлу>
#   storage/attachments/<id елемента>/<guid>.ext  -> storage/attachments/C0005/<назва файлу>
#   storage/clients/<клієнт>/<guid>.ext           -> storage/clients/<клієнт>/<назва файлу>
#   storage/project-attachments/<проєкт>/<guid>   -> .../<назва файлу>
#   storage/client-verifications/<id>/<guid>      -> .../<назва файлу>
# і оновлює file_path у базі. Файли з не-GUID назвами (напр. storage/components/... від макросів)
# не чіпаються. Скрипт можна запускати повторно: вже перейменоване він пропускає.
#
# Запуск -- у разовому контейнері з образу api (там є bash, psql і змінна ConnectionString),
# із ЗУПИНЕНИМ сервером api, щоб ніхто не завантажував файли під час перейменування:
#   sudo docker compose -p easypdm -f docker-compose.yml -f docker-compose.uk.yml stop api
#   sudo docker compose -p easypdm -f docker-compose.yml -f docker-compose.uk.yml run --rm --no-deps \
#        -v "$PWD/tools:/tools:ro" --entrypoint bash api /tools/rename-storage-files.sh          # перегляд
#   ... те саме з  -e APPLY=1  після "--no-deps"                                                  # виконання
#   sudo docker compose -p easypdm -f docker-compose.yml -f docker-compose.uk.yml up -d
#
# Змінні: APPLY=1 -- справді перейменувати (без неї -- лише показати план);
#         STORAGE_ROOT (за замовч. $StorageRoot або /data/storage);
#         ConnectionString (як у сервера) або стандартні PGHOST/PGUSER/PGPASSWORD/PGDATABASE.
set -euo pipefail

APPLY="${APPLY:-0}"
STORAGE_ROOT="${STORAGE_ROOT:-${StorageRoot:-/data/storage}}"
STORAGE_ROOT="${STORAGE_ROOT%/}"

# --- підключення до бази з рядка ConnectionString сервера ---
if [[ -n "${ConnectionString:-}" ]]; then
    IFS=';' read -ra parts <<< "$ConnectionString"
    for kv in "${parts[@]}"; do
        key="${kv%%=*}"; val="${kv#*=}"
        case "${key,,}" in
            host|server) export PGHOST="$val" ;;
            port) export PGPORT="$val" ;;
            database) export PGDATABASE="$val" ;;
            username|user\ id|userid|user) export PGUSER="$val" ;;
            password) export PGPASSWORD="$val" ;;
        esac
    done
fi

psql_q() { psql -X -v ON_ERROR_STOP=1 -At -F $'\t' "$@"; }

# --- та сама очистка назви, що й ReadableStorage.SafeFileName у сервері ---
safe_name() {
    local n="$1"
    n="${n##*/}"; n="${n##*\\}"
    n="$(printf '%s' "$n" | tr '\000-\037\177' '_' | sed 's/[\\/:*?"<>|]/_/g')"
    # обрізати пробіли на початку/в кінці та крапки/пробіли в кінці
    n="$(printf '%s' "$n" | sed -E 's/^[[:space:]]+//; s/[[:space:]]+$//; s/[. ]+$//')"
    if [[ -z "$n" || "$n" =~ ^\.+$ ]]; then n="file"; fi
    local stem ext
    if [[ "$n" == .* && "${n:1}" != *.* ]]; then stem="$n"; ext=""
    elif [[ "$n" == *.* ]]; then stem="${n%.*}"; ext=".${n##*.}"
    else stem="$n"; ext=""; fi
    case "${stem^^}" in
        CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]) stem="${stem}_" ;;
    esac
    if (( ${#stem} + ${#ext} > 180 )); then
        (( ${#ext} > 20 )) && ext=""
        stem="${stem:0:$((180 - ${#ext}))}"
    fi
    printf '%s%s' "$stem" "$ext"
}

# Чи є в папці файл з такою назвою без урахування регістру (як бачить SMB/Windows).
exists_ci() {
    local dir="$1" name="$2" f
    [[ -d "$dir" ]] || return 1
    shopt -s nocasematch
    for f in "$dir"/*; do
        [[ -e "$f" ]] || continue
        if [[ "${f##*/}" == "$name" ]]; then shopt -u nocasematch; return 0; fi
    done
    shopt -u nocasematch
    return 1
}

# Перша вільна назва в папці: "назва.ext", "назва (2).ext", ...
pick_name() {
    local dir="$1" name="$2" stem ext n=2 cand
    if ! exists_ci "$dir" "$name"; then printf '%s' "$name"; return; fi
    if [[ "$name" == *.* && "$name" != .* ]]; then stem="${name%.*}"; ext=".${name##*.}"; else stem="$name"; ext=""; fi
    while :; do
        cand="$stem ($n)$ext"
        if ! exists_ci "$dir" "$cand"; then printf '%s' "$cand"; return; fi
        n=$((n + 1))
    done
}

GUID_RE='^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}(\.[^/]*)?$'

# Рядки: таблиця, id, поточний шлях, назва файлу, мітка-номер (лише для вкладень елементів), id елемента.
read -r -d '' QUERY <<'SQL' || true
WITH lbl AS (
    SELECT id,
           CASE WHEN item_number IS NULL THEN NULL
                ELSE COALESCE(item_number_prefix, '') ||
                     CASE WHEN COALESCE(item_number_digits, 0) > length(item_number::text)
                          THEN lpad(item_number::text, item_number_digits, '0')
                          ELSE item_number::text END
           END AS label
    FROM items
)
SELECT 'items', i.id, i.file_path, translate(i.file_name, E'\t\n\r', '   '), '', ''
  FROM items i WHERE i.file_path IS NOT NULL
UNION ALL
SELECT 'item_attachments', a.id, a.file_path, translate(a.file_name, E'\t\n\r', '   '), COALESCE(l.label, ''), a.item_id::text
  FROM item_attachments a LEFT JOIN lbl l ON l.id = a.item_id WHERE a.file_path IS NOT NULL
UNION ALL
SELECT 'client_nodes', c.id, c.file_path, translate(c.name, E'\t\n\r', '   '), '', ''
  FROM client_nodes c WHERE c.file_path IS NOT NULL
UNION ALL
SELECT 'project_attachments', p.id, p.file_path, translate(p.file_name, E'\t\n\r', '   '), '', ''
  FROM project_attachments p WHERE p.file_path IS NOT NULL
UNION ALL
SELECT 'item_client_verification_attachments', v.id, v.file_path, translate(v.file_name, E'\t\n\r', '   '), '', ''
  FROM item_client_verification_attachments v WHERE v.file_path IS NOT NULL
ORDER BY 1, 3;
SQL

echo "Сховище: $STORAGE_ROOT"
echo "Режим:   $([[ "$APPLY" == 1 ]] && echo 'ВИКОНАННЯ (APPLY=1)' || echo 'перегляд плану (додайте APPLY=1, щоб виконати)')"
echo

planned=0; done_n=0; skipped=0; missing=0; failed=0
declare -A reserved=()   # шляхи, вже обрані в цьому запуску (для режиму перегляду)
declare -A old_dirs=()

while IFS=$'\t' read -r table id path name label item_id; do
    [[ -z "$table" ]] && continue
    base="${path##*/}"
    if ! [[ "$base" =~ $GUID_RE ]]; then skipped=$((skipped + 1)); continue; fi
    case "$path" in "$STORAGE_ROOT"/*) ;; *) echo "ПРОПУСК (поза сховищем): $path"; skipped=$((skipped + 1)); continue ;; esac
    if [[ ! -f "$path" ]]; then echo "НЕМАЄ ФАЙЛУ: $table $id $path"; missing=$((missing + 1)); continue; fi

    dir="${path%/*}"
    if [[ "$table" == item_attachments && "$dir" == "$STORAGE_ROOT/attachments/"* ]]; then
        folder="$item_id"
        if [[ -n "$label" ]]; then
            folder="$(safe_name "$label")"
            [[ "$folder" == file ]] && folder="$item_id"
        fi
        dir="$STORAGE_ROOT/attachments/$folder"
    fi

    want="$(safe_name "$name")"
    # Імена, вже «зайняті» в цьому запуску, теж треба обійти (у режимі перегляду файлів ще немає).
    pick="$(pick_name "$dir" "$want")"
    if [[ -n "${reserved["${dir,,}/${pick,,}"]:-}" ]]; then
        stem="${want%.*}"; ext=""; [[ "$want" == *.* && "$want" != .* ]] && ext=".${want##*.}" || stem="$want"
        n=2
        while :; do
            cand="$stem ($n)$ext"
            if ! exists_ci "$dir" "$cand" && [[ -z "${reserved["${dir,,}/${cand,,}"]:-}" ]]; then pick="$cand"; break; fi
            n=$((n + 1))
        done
    fi
    new="$dir/$pick"
    reserved["${dir,,}/${pick,,}"]=1
    planned=$((planned + 1))
    echo "$table: ${path#"$STORAGE_ROOT"/}  ->  ${new#"$STORAGE_ROOT"/}"

    if [[ "$APPLY" == 1 ]]; then
        mkdir -p "$dir"
        mv -n -- "$path" "$new"
        if [[ ! -f "$new" || -e "$path" ]]; then
            echo "  ПОМИЛКА переміщення, рядок не змінено"; failed=$((failed + 1)); continue
        fi
        # Змінні psql (:'new') підставляються лише у вхідному потоці, не в -c.
        res="$(psql_q -q -v new="$new" -v id="$id" -v old="$path" \
               <<< "UPDATE $table SET file_path = :'new' WHERE id = :'id' AND file_path = :'old' RETURNING 1;" 2>&1 || true)"
        if [[ "$res" == 1 ]]; then
            done_n=$((done_n + 1))
            old_dirs["${path%/*}"]=1
        else
            mv -n -- "$new" "$path" || true
            echo "  ПОМИЛКА оновлення бази, файл повернено"; failed=$((failed + 1))
        fi
    fi
done < <(psql_q <<< "$QUERY")

# Порожні старі папки attachments/<guid> більше не потрібні.
if [[ "$APPLY" == 1 ]]; then
    for d in "${!old_dirs[@]}"; do
        [[ "$d" == "$STORAGE_ROOT/attachments/"* ]] && rmdir --ignore-fail-on-non-empty -- "$d" 2>/dev/null || true
    done
fi

echo
echo "Заплановано: $planned; виконано: $done_n; пропущено (вже читабельні/поза сховищем): $skipped; файлів немає: $missing; помилок: $failed"
