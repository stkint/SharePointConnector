namespace ScaFlex.SharePointConnector.Services;

public sealed record ListPresentation(
    string Title, IReadOnlyList<ListColumn> Columns, IReadOnlyList<ListRow> Rows,
    bool Truncated, string Mode, string? LabelField, string? ColorField,
    bool ShowHeader, bool ShowCount, int? Refresh, string TenantCss, string[]? EditableFields = null, string? ListUrl = null)
{
    public static ListPresentation Create(ListTable source, AllowedClient tenant,
        string? mode, string? columns, string? filterField, string? filterValue,
        string? labelField, string? colorField, bool showHeader, bool showCount, int? refresh)
    {
        mode = string.IsNullOrWhiteSpace(mode) ? "table" : mode.Trim().ToLowerInvariant();
        if (mode is not ("table" or "cards" or "indicator"))
            throw new ArgumentException("Mode inconnu : table, cards ou indicator.");
        ListColumn Find(string name) => source.Columns.FirstOrDefault(c =>
            string.Equals(c.Name, name.Trim(), StringComparison.OrdinalIgnoreCase))
            ?? throw new ArgumentException("Nom interne de colonne inconnu.");
        var selected = string.IsNullOrWhiteSpace(columns) ? source.Columns.ToArray() :
            columns.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Select(Find).DistinctBy(c => c.Name, StringComparer.OrdinalIgnoreCase).ToArray();
        if (selected.Length == 0) throw new ArgumentException("Aucune colonne selectionnee.");
        if (filterValue is not null && string.IsNullOrWhiteSpace(filterField))
            throw new ArgumentException("filterField requis avec filterValue.");
        if (!string.IsNullOrWhiteSpace(filterField) && filterValue is null)
            throw new ArgumentException("filterValue requis avec filterField.");
        var rows = source.Rows;
        if (!string.IsNullOrWhiteSpace(filterField))
        {
            var key = Find(filterField).Name;
            rows = rows.Where(r => r.Fields.TryGetValue(key, out var value) &&
                string.Equals(value, filterValue, StringComparison.OrdinalIgnoreCase)).ToArray();
        }
        var label = string.IsNullOrWhiteSpace(labelField) ?
            (source.Columns.FirstOrDefault(c => c.Name == "Title") ?? selected[0]).Name : Find(labelField).Name;
        var color = string.IsNullOrWhiteSpace(colorField) ? null : Find(colorField).Name;
        // Only a server-validated tenant GUID determines the optional CSS path.
        var css = $"/css/clients/{Guid.Parse(tenant.TenantId):D}.css";
        return new(source.Title, selected, rows, source.Truncated, mode, label, color,
            showHeader, showCount, refresh, css);
    }

    public static string Value(ListRow row, string? field) =>
        field is not null && row.Fields.TryGetValue(field, out var value) ? value : "";
}

public sealed record ChoiceEditorModel(ListPresentation Presentation, ListRow Row, ListColumn Column);
