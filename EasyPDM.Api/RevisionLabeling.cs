// ePDM-uk: NOT USED ANY MORE. Revision labels are no longer letters (A, B, ..., Z, AA) computed
// from items.revision_number: since migration 082 they are phases R / Y / G with a counter
// ("R3", "G1"), read from the database -- revision_label(item_id, revision_number) in SQL, see
// RevisionPhases.cs. Kept only so the old letter scheme is documented next to the new one; do
// not call it for anything shown to users or written into file names.
[System.Obsolete("Revision labels come from the database (revision_label), see RevisionPhases.cs.")]
static class RevisionLabeling
{
    public static string Label(int n)
    {
        var value = n;
        var label = "";
        while (value > 0)
        {
            var remainder = (value - 1) % 26;
            label = (char)('A' + remainder) + label;
            value = (value - 1) / 26;
        }
        return label.Length > 0 ? label : "A";
    }
}
