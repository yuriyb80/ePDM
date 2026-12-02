BEGIN;

-- Rejestr rezerwacji numerów części ("Призначення номерів", zob. PartNumberEndpoints.cs).
-- Niezależny od items.item_number: inżynier rezerwuje 5-cyfrowy numer, zanim część w ogóle
-- powstanie w CAD/ePDM. Numer (00001-99999) jest losowany i unikalny dla WSZYSTKICH typów
-- razem -- 01002, 01002E i 01002P nie mogą istnieć obok siebie, bo różnią się tylko literą,
-- którą łatwo zgubić przy przepisywaniu.
--
-- Kody projektów to osobna, prosta lista (łacinka, cyfry, _ i -), nie tabela projects: kod
-- rezerwacji bywa nadawany projektom, których jeszcze nie ma w ePDM, a raz wpisany ma
-- się pojawiać do ponownego wyboru.
CREATE TABLE IF NOT EXISTS part_number_projects (
    code        TEXT PRIMARY KEY CHECK (code ~ '^[A-Z][A-Z0-9_-]{0,19}$'),
    created_at  TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS part_number_reservations (
    id            SERIAL PRIMARY KEY,
    number        INTEGER NOT NULL UNIQUE CHECK (number BETWEEN 1 AND 99999),
    part_type     TEXT NOT NULL CHECK (part_type IN ('manufacturing', 'electro', 'purchased')),
    part_code     TEXT NOT NULL UNIQUE,
    project_code  TEXT NOT NULL REFERENCES part_number_projects(code),
    name          TEXT NOT NULL CHECK (btrim(name) <> ''),
    engineer      TEXT NOT NULL CHECK (btrim(engineer) <> ''),
    reserved_on   DATE NOT NULL,
    note          TEXT,
    created_by    UUID REFERENCES users(id) ON DELETE SET NULL,
    created_at    TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_part_number_reservations_project ON part_number_reservations (project_code);

COMMIT;
