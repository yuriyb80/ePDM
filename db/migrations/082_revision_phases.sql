BEGIN;

-- ePDM-uk: revision phases R / Y / G (maturity of the design), shown as the revision label.
--
--   R  development and prototypes        R1, R2, ...
--   Y  pre-series, pilot, qualification   Y1, Y2, ...
--   G  serial production                  G1, G2, ...
--
-- The phase is a second axis next to the status (w_pracy -> sprawdzany -> wydany): the status
-- says whether ONE revision is approved, the phase says how mature the design is. items.
-- revision_number stays the internal, ever-growing key used by attachments, CAD versions,
-- revision comments and client verifications; this table only maps each revision number of an
-- item to its phase and to its counter within that phase, which restarts at 1 when the phase
-- changes (R5 -> G1).
--
-- Rules (enforced by the API, ItemEndpoints.cs / RevisionPhases.cs):
--   * the phase only moves forward, R < Y < G; it can jump R -> G;
--   * it can be chosen while the item is "w_pracy" in a revision that has not been sent for
--     review yet: when the item is created, or after "wydany"/"anulowana" -> "w_pracy";
--   * purchased, standard and client-supplied items (properties.rodzaj Zakupowa/Zakupowe/
--     Normalia/Klienta) are always G;
--   * an assembly in phase Y or G cannot contain components in phase R.
--
-- A new revision (item created, or revision_number raised) gets its row from the trigger
-- below: the phase of the previous revision with the counter + 1, or R1 / G1 for the first
-- one. An explicit choice of the user then updates that row.
CREATE TABLE IF NOT EXISTS item_revision_phases (
    item_id         UUID NOT NULL REFERENCES items(id) ON DELETE CASCADE,
    revision_number INTEGER NOT NULL,
    phase           TEXT NOT NULL CHECK (phase IN ('R', 'Y', 'G')),
    phase_seq       INTEGER NOT NULL CHECK (phase_seq >= 1),
    set_by          UUID REFERENCES users(id) ON DELETE SET NULL,
    set_at          TIMESTAMPTZ NOT NULL DEFAULT now(),
    PRIMARY KEY (item_id, revision_number)
);
GRANT SELECT, INSERT, UPDATE, DELETE ON item_revision_phases TO CURRENT_USER;

CREATE OR REPLACE FUNCTION revision_phase_rank(p TEXT) RETURNS INTEGER
LANGUAGE sql IMMUTABLE AS $$
    SELECT CASE p WHEN 'R' THEN 1 WHEN 'Y' THEN 2 WHEN 'G' THEN 3 END;
$$;

-- 'G' for kinds that are never developed in-house, NULL when the phase is free to choose.
CREATE OR REPLACE FUNCTION revision_phase_fixed(props JSONB) RETURNS TEXT
LANGUAGE sql IMMUTABLE AS $$
    SELECT CASE WHEN props->>'rodzaj' IN ('Zakupowa', 'Zakupowe', 'Normalia', 'Klienta') THEN 'G' END;
$$;

-- Label of one revision of an item ("R3", "G1"). Fallback for a revision without a row
-- (should not happen after this migration): R + number, the same as the migration assigns.
CREATE OR REPLACE FUNCTION revision_label(p_item UUID, p_rev INTEGER) RETURNS TEXT
LANGUAGE sql STABLE AS $$
    SELECT CASE WHEN p_rev IS NULL THEN NULL ELSE COALESCE(
        (SELECT phase || phase_seq FROM item_revision_phases
          WHERE item_id = p_item AND revision_number = p_rev),
        'R' || p_rev) END;
$$;

CREATE OR REPLACE FUNCTION revision_phase(p_item UUID, p_rev INTEGER) RETURNS TEXT
LANGUAGE sql STABLE AS $$
    SELECT CASE WHEN p_rev IS NULL THEN NULL ELSE COALESCE(
        (SELECT phase FROM item_revision_phases
          WHERE item_id = p_item AND revision_number = p_rev),
        'R') END;
$$;

CREATE OR REPLACE FUNCTION items_revision_phase_trg() RETURNS trigger
LANGUAGE plpgsql AS $$
DECLARE
    prev_phase TEXT;
    prev_seq   INTEGER;
    fixed      TEXT;
    new_phase  TEXT;
    new_seq    INTEGER;
BEGIN
    IF NEW.item_type NOT IN ('part', 'assembly') OR NEW.revision_number IS NULL THEN
        RETURN NULL;
    END IF;
    IF EXISTS (SELECT 1 FROM item_revision_phases
                WHERE item_id = NEW.id AND revision_number = NEW.revision_number) THEN
        RETURN NULL;
    END IF;

    SELECT phase, phase_seq INTO prev_phase, prev_seq
      FROM item_revision_phases
     WHERE item_id = NEW.id AND revision_number < NEW.revision_number
     ORDER BY revision_number DESC
     LIMIT 1;

    fixed := revision_phase_fixed(NEW.properties);
    IF prev_phase IS NULL THEN
        -- First known revision: its own number, the same as the migration below maps old data
        -- (a new item starts at revision 1, so R1 / G1).
        new_phase := COALESCE(fixed, 'R');
        new_seq := GREATEST(NEW.revision_number, 1);
    ELSIF fixed IS NOT NULL AND fixed <> prev_phase THEN
        new_phase := fixed;
        new_seq := 1;
    ELSE
        new_phase := prev_phase;
        new_seq := prev_seq + 1;
    END IF;

    INSERT INTO item_revision_phases (item_id, revision_number, phase, phase_seq)
    VALUES (NEW.id, NEW.revision_number, new_phase, new_seq)
    ON CONFLICT DO NOTHING;
    RETURN NULL;
END;
$$;

DROP TRIGGER IF EXISTS items_revision_phase ON items;
CREATE TRIGGER items_revision_phase
    AFTER INSERT OR UPDATE OF revision_number ON items
    FOR EACH ROW EXECUTE FUNCTION items_revision_phase_trg();

-- Existing data: every revision so far becomes R with the same number (A -> R1, B -> R2, ...);
-- purchased / standard / client-supplied items become G the same way. Individual items are
-- corrected afterwards by an administrator (PATCH /api/items/{id}/phase with correction=true).
INSERT INTO item_revision_phases (item_id, revision_number, phase, phase_seq)
SELECT i.id, g.r, COALESCE(revision_phase_fixed(i.properties), 'R'), g.r
FROM items i
CROSS JOIN LATERAL generate_series(1, i.revision_number) AS g(r)
WHERE i.item_type IN ('part', 'assembly') AND i.revision_number >= 1
ON CONFLICT DO NOTHING;

-- Phase changes are written to the item history as change = 'phase' (old/new label).
ALTER TABLE item_change_history DROP CONSTRAINT IF EXISTS item_change_history_change_check;
ALTER TABLE item_change_history ADD CONSTRAINT item_change_history_change_check
    CHECK (change IN ('name', 'property_set', 'property_removed', 'tag_added', 'tag_removed', 'phase'));

COMMIT;
