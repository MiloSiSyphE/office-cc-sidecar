namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    // Replace bindings on existing series (including their formatting and
    // axis groups). Do not discard and rebuild an existing chart on failure.
    void RebindSeries(Com chart, Com collection, Com src, string address)
    {
        if (PivotName(chart) != null)
            throw new ArgumentException("A PivotChart must be changed through its linked PivotTable.");
        ChartRules.Source(address, null, "line");
        var (a, b) = Cell.Rectangle(address);
        int count = collection.Int("Count");
        if (b.Col - a.Col != count || chart.Object("FullSeriesCollection").Int("Count") != count)
            throw new ArgumentException("Use a rectangle matching the existing series count and clear chart series filters first.");
        string A1(Cell first, Cell last) => src.Range($"{first}:{last}").Text("Address", true, true, 1, true);
        var categories = A1(new(a.Row + 1, a.Col), new(b.Row, a.Col));
        var pending = new List<(Com Series, string Old, string Formula)>();
        for (int i = 1; i <= count; i++)
        {
            var s = collection.Item(i);
            if (!VisualRules.Types.ContainsValue(s.Int("ChartType")))
                throw new ArgumentException("Only category-based series can be rebound.");
            string header = src.Range(new Cell(a.Row, a.Col + i).ToString()).Text("Address", true, true, 1, true);
            string values = A1(new(a.Row + 1, a.Col + i), new(b.Row, a.Col + i));
            pending.Add((s, s.Text("Formula"), $"=SERIES({header},{categories},{values},{i})"));
        }
        int applied = 0;
        try
        {
            foreach (var update in pending)
            {
                update.Series.Set("Formula", update.Formula);
                applied++;
                if (update.Series.Object("Points").Int("Count") != b.Row - a.Row)
                    throw new InvalidOperationException("Point count changed unexpectedly. Check hidden rows and filters.");
            }
        }
        catch (Exception failure)
        {
            var errors = new List<string>();
            for (int i = applied - 1; i >= 0; i--)
                try { pending[i].Series.Set("Formula", pending[i].Old); }
                catch (Exception e) { errors.Add(e.Message); }
            if (errors.Count > 0)
                throw new InvalidOperationException($"Binding failed: {failure.Message}. Restore series from backup: {string.Join(", ", errors)}", failure);
            throw;
        }
    }

    void ModifyChart(Com sheet, Com frame)
    {
        var chart = frame.Object("Chart");
        var collection = chart.Object("SeriesCollection");
        int count = collection.Int("Count");
        bool Any(params string[] keys) => keys.Any(HasVisual);
        if (Opt("source_range") is string address)
        {
            if (args.EnumerateObject().Any(p => p.Name is not ("sheet" or "chart_name" or "expected_workbook" or "source_sheet" or "source_range")))
                throw new ArgumentException("Submit a range rebind and style changes separately.");
            RebindSeries(chart, collection, Sheet(Opt("source_sheet") ?? Arg("sheet")), address);
            return;
        }
        if (HasVisual("source_sheet")) throw new ArgumentException("Supply source_range with source_sheet.");
        string? type = Opt("chart_type"), seriesType = Opt("series_type"), axis = Opt("axis");
        bool perSeries = Any("series_type", "axis_group", "series_color_hex", "line_width"), labels = Any("data_labels", "label_format");
        bool axisChange = Any("axis_title", "axis_format", "axis_min", "axis_max", "gridlines");
        if (!perSeries && !labels && !axisChange && !Any("chart_type", "title", "show_title", "legend", "dest_range"))
            throw new ArgumentException("Supply at least one chart change.");
        if (axisChange != (axis != null)) throw new ArgumentException("Specify both an axis and axis properties to change.");
        if (axis == "category" && Any("axis_min", "axis_max")) throw new ArgumentException("Scale limits require a value axis.");
        double? min = VisualRules.Scale(Opt("axis_min")), max = VisualRules.Scale(Opt("axis_max"));
        if (min >= max) throw new ArgumentException("axis_min must be lower than axis_max.");
        if (Opt("title")?.Length > 255 || Opt("axis_title")?.Length > 255 || HasVisual("title") && VisualFlag("show_title") == false)
            throw new ArgumentException("Use titles up to 255 characters; do not hide a newly supplied title.");
        int? index = VisualIndex("series_index");
        if (index is < 1 || index > count || (perSeries || HasVisual("series_name")) && index == null ||
            index != null && !perSeries && !labels)
            throw new ArgumentException("Specify a valid one-based series_index for series edits.");
        if (type != null && (perSeries || index != null))
            throw new ArgumentException("Change the overall type and individual series in separate calls.");
        if (type == "pie" && count != 1) throw new ArgumentException("Pie charts need exactly one series.");
        if (type is "pie" or "doughnut" && axisChange) throw new ArgumentException("This chart has no axes.");
        if (perSeries && PivotName(chart) != null) throw new ArgumentException("Per-series type, axis and color edits require a regular chart.");
        if (labels && (count == 0 || VisualFlag("data_labels") == false && HasVisual("label_format")))
            throw new ArgumentException("Provide a visible series and enable labels before formatting them.");
        Com? target = index.HasValue ? collection.Item(index.Value) : null;
        if (Opt("series_name") is string expected && !VisualSame(target!.Text("Name"), expected))
            throw new ArgumentException("Series changed. Refresh describe_chart before editing.");
        int? ink = Opt("series_color_hex") is string hex ? Cells.OleColor(hex) : null;
        if (HasVisual("line_width") && VisualRules.SeriesLayer(seriesType == null ? target!.Int("ChartType") : ChartRules.TypeId(seriesType)) != "Line")
            throw new ArgumentException("line_width requires a line series.");
        string? layer = null;
        if (ink.HasValue)
        {
            int targetType = seriesType is null ? target!.Int("ChartType") : ChartRules.TypeId(seriesType);
            layer = VisualRules.SeriesLayer(targetType)
                ?? throw new ArgumentException("Use a line, column, bar or area series for series_color_hex.");
        }
        (double Left, double Top, double Width, double Height)? place = Opt("dest_range") is string location
            ? VisualArea(sheet, location, frame.Text("Name"), true) : null;
        if (type != null) chart.Set("ChartType", VisualRules.Types[type]);
        if (seriesType != null) target!.Set("ChartType", VisualRules.Types[seriesType]);
        if (Opt("axis_group") is string group) target!.Set("AxisGroup", group == "primary" ? 1 : 2);
        if (ink is int color && layer != null)
            DrawColor(target!.Object("Format").Object(layer), color, layer == "Fill");
        if (args.TryGetProperty("line_width", out var width))
            target!.Object("Format").Object("Line").Set("Weight", width.GetSingle());
        if (axis != null)
        {
            var (kind, axisGroup) = AxisIds(axis);
            if (chart.Get("HasAxis", kind, axisGroup) is not true)
                throw new ArgumentException("That axis is not present. Inspect the chart and assign a series to that axis first.");
            var ax = chart.Object("Axes", kind, axisGroup);
            if (HasVisual("axis_min") && !min.HasValue) ax.Set("MinimumScaleIsAuto", true);
            if (HasVisual("axis_max") && !max.HasValue) ax.Set("MaximumScaleIsAuto", true);
            bool maxFirst = min.HasValue && max.HasValue && min.Value >= Convert.ToDouble(ax.Get("MaximumScale"));
            if (maxFirst) ax.Set("MaximumScale", max);
            if (min.HasValue) ax.Set("MinimumScale", min.Value);
            if (max.HasValue && !maxFirst) ax.Set("MaximumScale", max.Value);
            if (Opt("axis_title") is string axisTitle)
            {
                ax.Set("HasTitle", true);
                ax.Object("AxisTitle").Set("Text", axisTitle);
            }
            if (Opt("axis_format") is string fmt) ax.Object("TickLabels").Set("NumberFormat", fmt);
            if (VisualFlag("gridlines") is bool lines) ax.Set("HasMajorGridlines", lines);
        }
        if (labels)
        {
            for (int i = index ?? 1; i <= (index ?? count); i++)
            {
                using var batch = scope.Batch();
                var s = target ?? collection.Item(i);
                bool show = VisualFlag("data_labels") ?? true;
                s.Set("HasDataLabels", show);
                if (!show) continue;
                var data = s.Object("DataLabels");
                data.Set("ShowValue", true);
                if (Opt("label_format") is string fmt)
                {
                    data.Set("NumberFormatLinked", false);
                    data.Set("NumberFormat", fmt);
                }
            }
        }
        if (VisualFlag("show_title") is bool visible) chart.Set("HasTitle", visible);
        if (Opt("title") is string title)
        {
            chart.Set("HasTitle", true);
            chart.Object("ChartTitle").Set("Text", title);
        }
        if (Opt("legend") is string legend)
        {
            chart.Set("HasLegend", legend != "none");
            if (legend != "none") chart.Object("Legend").Set("Position", VisualRules.Legends[legend]);
        }
        if (place is { } box)
        {
            frame.Set("Left", box.Left);
            frame.Set("Top", box.Top);
            frame.Set("Width", box.Width);
            frame.Set("Height", box.Height);
        }
    }

    object DescribePivot(Com pivot)
    {
        var cache = pivot.Object("PivotCache");
        var fields = pivot.Object("PivotFields");
        object Metadata(Com field)
        {
            int orientation = field.Int("Orientation");
            int? function = orientation == 4 ? VisualNumber(field, "Function") : null;
            return new
            {
                name = field.Text("Name"),
                source = VisualRead(() => field.Text("SourceName")),
                orientation = orientation == 4 ? "value" : VisualRules.Label(VisualRules.Orientations, orientation),
                position = orientation == 0 ? null : VisualValue(field, "Position"),
                aggregation = VisualRules.Label(VisualRules.Aggregations, function),
                function,
                numberFormat = orientation == 4 ? VisualRead(() => field.Text("NumberFormat")) : null,
                currentPage = orientation == 3 ? VisualRead(() => field.Object("CurrentPage").Text("Name")) : null,
                allItemsVisible = orientation is 1 or 2 or 3 ? VisualValue(field, "AllItemsVisible") : null,
                layout = orientation != 1 ? null : VisualValue(field, "LayoutCompactRow") is true ? "compact" :
                    VisualNumber(field, "LayoutForm") switch { 0 => "tabular", 1 => "outline", _ => null }
            };
        }
        object? items = null;
        if (Opt("item_field") is string itemField)
        {
            var all = VisualNamed(fields, itemField).Object("PivotItems");
            int count = all.Int("Count"), offset = VisualIndex("offset") ?? 0;
            if (offset > count) throw new ArgumentException("Item offset exceeds item count.");
            var page = new List<object>();
            for (int i = offset + 1; i <= count && page.Count < 100; i++)
            {
                using var batch = scope.Batch();
                var item = all.Item(i);
                page.Add(new { name = item.Text("Name"), visible = VisualValue(item, "Visible") });
            }
            items = new { field = itemField, count, offset, items = page, nextOffset = offset + page.Count < count ? (int?)(offset + page.Count) : null };
        }
        else if (HasVisual("offset")) throw new ArgumentException("Provide item_field with offset.");
        int sourceType = cache.Int("SourceType");
        return new
        {
            name = pivot.Text("Name"),
            range = pivot.Object("TableRange2").Address(),
            bodyRange = pivot.Object("TableRange1").Address(),
            cacheIndex = cache.Int("Index"),
            sourceType,
            source = sourceType == 1 ? VisualValue(cache, "SourceData") as string : null,
            olap = cache.Get("OLAP"),
            rowGrand = pivot.Get("RowGrand"),
            columnGrand = pivot.Get("ColumnGrand"),
            style = VisualRead(() => pivot.Text("TableStyle2")),
            fields = Enumerate(fields, Metadata),
            values = Enumerate(pivot.Object("DataFields"), Metadata),
            items
        };
    }

    void MovePivot(Com sheet, Com pivot)
    {
        var cell = Cell.Parse(Arg("dest_cell"));
        var range = pivot.Object("TableRange2");
        int row = range.Int("Row"), col = range.Int("Column");
        int height = range.Object("Rows").Int("Count"), width = range.Object("Columns").Int("Count");
        var bottom = new Cell(cell.Row + height - 1, cell.Col + width - 1);
        bottom.Check();
        if (cell.Row < row + height && cell.Col < col + width && bottom.Row >= row && bottom.Col >= col)
            throw new ArgumentException("Choose an empty destination outside the current report.");
        var area = sheet.Range($"{cell}:{bottom}");
        if (Convert.ToDouble(app.Object("WorksheetFunction").Call("CountA", area.Raw)) > 0 ||
            area.Get("MergeCells") is not false)
            throw new ArgumentException("The entire new PivotTable footprint must be blank and unmerged.");
        // Location points to the body. Include the offset of any page filters.
        var body = pivot.Object("TableRange1");
        int targetRow = cell.Row + body.Int("Row") - row, targetCol = cell.Col + body.Int("Column") - col;
        pivot.Set("Location", $"'{sheet.Text("Name").Replace("'", "''")}'!R{targetRow}C{targetCol}");
        var result = pivot.Object("TableRange2");
        if (result.Int("Row") != cell.Row || result.Int("Column") != cell.Col)
            throw new InvalidOperationException($"Excel positioned the report at {result.Address()} instead of {cell}.");
    }

    void KeepPivotItem(Com field)
    {
        int orientation = field.Int("Orientation");
        if (orientation is not (1 or 2 or 3))
            throw new ArgumentException("Choose a row, column or page field. Move a hidden field to a report area first.");
        var items = field.Object("PivotItems");
        string name = Arg("item");
        var keep = VisualNamed(items, name);
        if (orientation == 3)
        {
            if (field.Get("EnableMultiplePageItems") is true) field.Set("EnableMultiplePageItems", false);
            field.Set("CurrentPage", name);
            if (!VisualSame(field.Object("CurrentPage").Text("Name"), name))
                throw new InvalidOperationException("Excel did not select the requested report filter.");
            return;
        }
        int count = items.Int("Count");
        if (count > 5000) throw new ArgumentException("For more than 5,000 items use a page field for the selection.");
        if (field.Object("PivotFilters").Int("Count") != 0)
            throw new ArgumentException("This field already has a label or value filter. Clear it explicitly first.");
        // Make the requested item visible first, so there is always a visible
        // member. Reverse any successful per-item changes if Excel rejects one.
        var changed = new Stack<(Com Item, bool WasVisible)>();
        try
        {
            if (keep.Get("Visible") is false)
            {
                keep.Set("Visible", true);
                changed.Push((keep, false));
            }
            for (int i = 1; i <= count; i++)
            {
                var entry = items.Item(i);
                if (VisualSame(entry.Text("Name"), name) || entry.Get("Visible") is not true) continue;
                entry.Set("Visible", false);
                changed.Push((entry, true));
            }
        }
        catch (Exception failure)
        {
            bool restored = true;
            while (changed.TryPop(out var change))
                try { change.Item.Set("Visible", change.WasVisible); }
                catch { restored = false; }
            if (!restored) throw new InvalidOperationException("Filter rollback was incomplete. Reinspect the affected field.", failure);
            throw;
        }
    }

    static void PlacePivotField(Com pivot, Com field, int orientation, int? position)
    {
        int old = field.Int("Orientation");
        if (old == 4) throw new ArgumentException("Use set_value to edit a data field.");
        if (position.HasValue)
        {
            var group = orientation switch
            {
                1 => "RowFields",
                2 => "ColumnFields",
                3 => "PageFields",
                _ => throw new ArgumentException("A hidden field cannot have a position.")
            };
            int max = pivot.Object(group).Int("Count") + (orientation == old ? 0 : 1);
            if (position.Value < 1 || position.Value > max)
                throw new ArgumentException($"The position must be between 1 and {max}.");
        }
        int? oldPosition = old != 0 ? field.Int("Position") : null;
        try
        {
            if (old != orientation) field.Set("Orientation", orientation);
            if (position.HasValue) field.Set("Position", position.Value);
        }
        catch (Exception failure)
        {
            try
            {
                if (old != orientation) field.Set("Orientation", old);
                if (oldPosition.HasValue) field.Set("Position", oldPosition.Value);
            }
            catch (Exception restore)
            {
                throw new InvalidOperationException($"Field edit failed: {failure.Message}. Restore failed: {restore.Message}", failure);
            }
            throw;
        }
    }

    static void SwapPivotFields(Com pivot, Com a, Com b)
    {
        int first = a.Int("Orientation"), second = b.Int("Orientation");
        if (first is not (1 or 2) || second is not (1 or 2) || VisualSame(a.Text("Name"), b.Text("Name")))
            throw new ArgumentException("Choose two different fields in the row or column area.");
        int firstPosition = a.Int("Position"), secondPosition = b.Int("Position");
        // Keep the temporary two-fields-on-one-axis state out of the sheet.
        pivot.Set("ManualUpdate", true);
        try
        {
            if (first != second)
            {
                a.Set("Orientation", second);
                b.Set("Orientation", first);
            }
            a.Set("Position", secondPosition);
            b.Set("Position", firstPosition);
        }
        catch (Exception failure)
        {
            try
            {
                a.Set("Orientation", first);
                b.Set("Orientation", second);
                a.Set("Position", firstPosition);
                b.Set("Position", secondPosition);
            }
            catch (Exception rollback)
            {
                throw new InvalidOperationException($"Swap failed: {failure.Message}. Restore failed: {rollback.Message}", failure);
            }
            throw;
        }
        finally { pivot.Set("ManualUpdate", false); }
    }

    void ChangePivotValue(Com pivot, bool create)
    {
        string name = Arg("field");
        string? agg = Opt("aggregation"), caption = Opt("caption"), format = Opt("number_format");
        if (!create && agg == null && caption == null && format == null)
            throw new ArgumentException("Supply aggregation, caption, or number_format.");
        if (caption?.Length > 255 || caption?.StartsWith('=') == true || format?.Length > 255)
            throw new ArgumentException("Use a short literal caption and a format up to 255 characters.");
        var current = pivot.Object("DataFields");
        if (create) caption ??= $"{agg ?? "sum"} ({name})";
        if (caption != null)
        {
            int count = current.Int("Count");
            for (int i = 1; i <= count; i++)
            {
                string existing = current.Item(i).Text("Name");
                if (VisualSame(caption, existing) && (create || !VisualSame(existing, name)))
                    throw new ArgumentException("That value caption is already in use.");
            }
        }
        var value = create
            ? pivot.Object("AddDataField", VisualNamed(pivot.Object("PivotFields"), name).Raw,
                caption, VisualRules.Aggregations[agg ?? "sum"])
            : VisualNamed(current, name);
        try
        {
            if (!create && agg != null) value.Set("Function", VisualRules.Aggregations[agg]);
            if (!create && caption != null) value.Set("Name", caption);
            if (format != null) value.Set("NumberFormat", format);
        }
        catch (Exception failure) when (create)
        {
            try { value.Set("Orientation", 0); }
            catch (Exception rollback)
            {
                throw new InvalidOperationException($"Failed to format new value: {failure.Message}. Restore failed: {rollback.Message}", failure);
            }
            throw;
        }
    }

    void ModifyPivot(Com sheet, Com pivot)
    {
        var cache = pivot.Object("PivotCache");
        if (cache.Get("OLAP") is true || cache.Int("SourceType") != 1)
            throw new InvalidOperationException("Edits require a worksheet-based, non-OLAP PivotTable.");
        if (pivot.Get("ManualUpdate") is true)
            throw new InvalidOperationException("This report already has deferred updates. Finish them before editing.");
        Com Field(string key = "field") => VisualNamed(pivot.Object("PivotFields"), Arg(key));
        switch (Arg("action"))
        {
            case "refresh":
                VisualRules.RequireActions(args, []);
                string source = cache.Text("SourceData");
                int open = source.IndexOf('['), close = source.IndexOf(']');
                if (open >= 0 && (close <= open || !VisualSame(source[(open + 1)..close], Workbook)))
                    throw new ArgumentException("External workbook refresh is not supported.");
                if (pivot.Call("RefreshTable") is not true)
                    throw new InvalidOperationException("Excel did not confirm a successful refresh.");
                break;
            case "move":
                VisualRules.RequireActions(args, ["dest_cell"], "dest_cell");
                MovePivot(sheet, pivot);
                break;
            case "move_field":
                VisualRules.RequireActions(args, ["field", "orientation", "position"], "field", "orientation");
                PlacePivotField(pivot, Field(), VisualRules.Orientations[Arg("orientation")], VisualIndex("position"));
                break;
            case "swap_fields":
                VisualRules.RequireActions(args, ["field", "other_field"], "field", "other_field");
                SwapPivotFields(pivot, Field(), Field("other_field"));
                break;
            case "add_value":
            case "set_value":
                VisualRules.RequireActions(args, ["field", "aggregation", "caption", "number_format"], "field");
                ChangePivotValue(pivot, Arg("action") == "add_value");
                break;
            case "layout":
                VisualRules.RequireActions(args, ["layout", "row_grand", "column_grand"]);
                if (!HasVisual("layout") && !HasVisual("row_grand") && !HasVisual("column_grand"))
                    throw new ArgumentException("Supply layout, row_grand or column_grand.");
                if (Opt("layout") is string layout) pivot.Call("RowAxisLayout", VisualRules.Layouts[layout]);
                if (VisualFlag("row_grand") is bool rows) pivot.Set("RowGrand", rows);
                if (VisualFlag("column_grand") is bool columns) pivot.Set("ColumnGrand", columns);
                break;
            case "filter":
                VisualRules.RequireActions(args, ["field", "item"], "field", "item");
                KeepPivotItem(Field());
                break;
            case "clear_filters":
                VisualRules.RequireActions(args, ["field"]);
                (HasVisual("field") ? Field() : pivot).Call("ClearAllFilters");
                break;
            default: throw new ArgumentException("Unsupported PivotTable operation.");
        }
    }
}
