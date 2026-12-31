using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    object ManageSheet()
    {
        var sheets = book.Object("Sheets");
        string action = Arg("action"), name = Arg("sheet_name");
        string? target = Opt("target_sheet");
        int count = sheets.Int("Count");
        void CheckNewName(string proposed)
        {
            if (proposed.Length is < 1 or > 31 || proposed.IndexOfAny(['[',']',':','*','?','/','\\']) >= 0
                || proposed.StartsWith('\'') || proposed.EndsWith('\''))
                throw new ArgumentException("Invalid Excel sheet name.");
            for (int i = 1; i <= count; i++)
            {
                using var batch = scope.Batch();
                if (sheets.Item(i).Text("Name").Equals(proposed, StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException("A sheet with that name already exists.");
            }
        }
        Com sheet;
        switch (action)
        {
            case "create":
                CheckNewName(name);
                sheet = book.Object("Worksheets").Object("Add", Type.Missing, sheets.Item(count).Raw);
                sheet.Set("Name", name);
                break;
            case "duplicate":
                string suffix = DateTime.Now.ToString("'_bak_'yyyyMMdd_HHmmss");
                target ??= name[..Math.Min(name.Length, 31 - suffix.Length)] + suffix;
                CheckNewName(target);
                var source = Sheet(name);
                int position = source.Int("Index") + 1;
                source.Call("Copy", Type.Missing, source.Raw);
                sheet = sheets.Item(position);
                sheet.Set("Name", target);
                break;
            case "rename":
                if (target == null) throw new ArgumentException("Provide target_sheet as the new name.");
                CheckNewName(target);
                sheet = Sheet(name);
                sheet.Set("Name", target);
                break;
            case "move":
                if (target == null || target.Equals(name, StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException("Provide a distinct target_sheet to move before.");
                sheet = Sheet(name);
                sheet.Call("Move", sheets.Item(target).Raw);
                break;
            default: throw new ArgumentException("Invalid sheet operation.");
        }
        return new { workbook = Workbook, action, sheet = sheet.Text("Name"), index = sheet.Int("Index") };
    }

    object CreateTable()
    {
        var (start, end) = Cell.Rectangle(Arg("source_range"));
        int rows = end.Row - start.Row + 1, cols = end.Col - start.Col + 1;
        string name = Arg("table_name"), kind = Opt("kind") ?? "table";
        if (rows < 2) throw new ArgumentException("The source needs a header and at least one data row.");
        if (!Regex.IsMatch(name, @"^[\p{L}_][\p{L}\p{N}_.]{0,254}\z"))
            throw new ArgumentException("Expected a valid Excel table name.");
        var sourceSheet = Sheet(Arg("source_sheet"));
        var source = sourceSheet.Range(Arg("source_range"));
        var destSheet = Sheet(Arg("dest_sheet"));
        var dest = Cell.Parse(Arg("dest_cell"));
        var headers = source.Object("Resize", 1, cols).Get("Value2");
        var names = Enumerable.Range(0, cols).Select(c => Convert.ToString(Cells.At(headers, 0, c)) ?? "").ToArray();
        if (names.Any(string.IsNullOrWhiteSpace) || names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != cols)
            throw new ArgumentException("Headers must be nonempty and unique.");
        var sameSheet = Arg("source_sheet").Equals(Arg("dest_sheet"), StringComparison.OrdinalIgnoreCase);
        var functions = app.Object("WorksheetFunction");
        void RequireBlank(Com area)
        {
            if (Convert.ToDouble(functions.Call("CountA", area.Raw)) > 0)
                throw new InvalidOperationException("Destination contains data. Use a new worksheet or empty destination.");
        }

        if (kind == "pivot")
        {
            string rowField = Opt("row_field") ?? names[0], valueField = Opt("value_field") ?? names[^1];
            if (!names.Contains(rowField) || !names.Contains(valueField) || rowField == valueField)
                throw new ArgumentException("Choose two distinct source headers for PivotTable row_field and value_field.");
            string? columnField = Opt("column_field");
            if (columnField != null && (!names.Contains(columnField) || columnField == rowField || columnField == valueField))
                throw new ArgumentException("Pivot column_field must name a third source header.");

            // Count typed keys, including a possible (blank) item. Numeric 12
            // and text "12" are distinct, even if they look the same in Excel.
            int ItemCount(string field, int capacity)
            {
                int column = start.Col + Array.IndexOf(names, field);
                var keys = new HashSet<object?>();
                for (int first = start.Row + 1; first <= end.Row; first += 32768)
                {
                    using var batch = scope.Batch();
                    int stop = Math.Min(end.Row, first + 32767);
                    var values = sourceSheet.Range($"{new Cell(first, column)}:{new Cell(stop, column)}").Get("Value2");
                    for (int r = 0; r <= stop - first; r++)
                    {
                        keys.Add(Cells.At(values, r, 0));
                        if (keys.Count > capacity)
                            throw new ArgumentException($"Pivot field '{field}' has too many items for this destination.");
                    }
                }
                return keys.Count;
            }
            // One row-label column, one total column, one or two header
            // rows, and one grand-total row.
            int width = columnField == null ? 2 : 2 + ItemCount(columnField, 16384 - dest.Col - 1);
            int extraRows = columnField == null ? 2 : 3;
            int height = extraRows + ItemCount(rowField, 1048577 - dest.Row - extraRows);
            var last = new Cell(dest.Row + height - 1, dest.Col + width - 1);
            last.Check();
            RequireBlank(destSheet.Range($"{dest}:{last}"));
            var caches = book.Object("PivotCaches");
            var cache = caches.Object("Create", 1, source.Text("Address", true, true, -4150, true));
            var pivot = cache.Object("CreatePivotTable", destSheet.Range(dest.ToString()).Raw, name);
            try
            {
                pivot.Object("PivotFields", rowField).Set("Orientation", 1);
                if (columnField != null) pivot.Object("PivotFields", columnField).Set("Orientation", 2);
                pivot.Call("AddDataField", pivot.Object("PivotFields", valueField).Raw, $"Sum ({valueField})", -4157);
                return new { workbook = Workbook, kind, name, sheet = Arg("dest_sheet"), range = pivot.Object("TableRange2").Address() };
            }
            catch (Exception error)
            {
                // Clear only the report created by this call, never the
                // preflight rectangle or a previously named PivotTable.
                try { pivot.Object("TableRange2").Call("Clear"); }
                catch (Exception cleanup)
                {
                    throw new InvalidOperationException($"Pivot setup failed: {error.Message}. Check '{name}'; cleanup failed: {cleanup.Message}", error);
                }
                throw;
            }
        }

        var bottom = new Cell(dest.Row + rows - 1, dest.Col + cols - 1);
        bottom.Check();
        var area = destSheet.Range($"{dest}:{bottom}");
        if (!sameSheet || start != dest)
        {
            if (sameSheet && dest.Col <= end.Col && bottom.Col >= start.Col && dest.Row <= end.Row && bottom.Row >= start.Row)
                throw new ArgumentException("Source and destination overlap.");
            RequireBlank(area);
            source.Call("Copy", area.Raw);
        }
        var table = destSheet.Object("ListObjects").Object("Add", 1, area.Raw, Type.Missing, 1);
        table.Set("Name", name);
        return new { workbook = Workbook, kind, name, sheet = Arg("dest_sheet"), range = table.Object("Range").Address() };
    }

    Com Components()
    {
        try
        {
            var project = book.Object("VBProject");
            if (project.Int("Protection") == 1) throw new UnauthorizedAccessException("VBA 工程已被密码锁定。请由工程所有者在 Excel 中解锁后重试。未更改信任中心。");
            return project.Object("VBComponents");
        }
        catch (UnauthorizedAccessException) { throw; }
        catch (Exception e)
        {
            int hr=e.GetBaseException().HResult;
            string reason=hr switch {
                unchecked((int)0x800AC472) or unchecked((int)0x80010001) or unchecked((int)0x8001010A) =>
                    "Excel 正在编辑或忙碌。请结束编辑后重试。",
                unchecked((int)0x800A03EC) => "VBA 工程不可访问。Excel 未说明具体原因，可能是信任中心或组织策略阻止访问。",
                unchecked((int)0x800A17B4) => "Excel 拒绝以编程方式访问 VBA 工程。",
                _ => "无法打开 VBA 工程，可能受信任中心或组织策略限制。"
            };
            throw new UnauthorizedAccessException($"{reason}未更改信任中心。请在 Excel 中检查宏设置或联系管理员。Excel 0x{hr:X8} · {e.Message}",e);
        }
    }

    static string SourceCode(Com code)
    {
        int count = code.Int("CountOfLines");
        return count == 0 ? "" : code.Text("Lines", 1, count);
    }

    bool HasProject() => book.Get("HasVBProject") as bool? ??
        throw new InvalidOperationException("无法确认是否包含 VBA 工程。未请求访问源码，未更改信任设置。");

    object ProjectStatus(TurnJournal? turn)
    {
        bool present=HasProject();
        turn?.SetState("vba-status.json",new {workbookId=app.BoundIdentity.Stamp,hasVbProject=present});
        return new {workbook=Workbook,status=present?"has_project":"no_project",hasVbProject=present,
            message=present?"工作簿包含 VBA 工程。未读取模块或源码。":"当前工作簿未包含 VBA 工程。未读取源码，也未修改信任设置。"};
    }

    object ListModules()
    {
        // HasVBProject does not inspect source and works even when access to
        // the VBA project object model is disabled. Avoid creating a project
        // by reading VBProject on a macro-free workbook.
        if (!HasProject())
            return new { workbook = Workbook, status="no_project", hasVbProject=false,
                message="当前工作簿未包含 VBA 工程。未尝试读取源码，也未修改信任设置。", modules=Array.Empty<object>() };
        var components = Components();
        var modules = new List<object>();
        int count = components.Int("Count");
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            var module = components.Item(i);
            string type = module.Int("Type") switch { 1 => "standard", 2 => "class", 3 => "form", 100 => "document", _ => "other" };
            modules.Add(new { name = module.Text("Name"), type, code = SourceCode(module.Object("CodeModule")) });
        }
        return new { workbook = Workbook, status="accessible", hasVbProject=true, modules };
    }

    object UpsertModule()
    {
        string name = Arg("module_name"), source = Arg("code");
        if (!Regex.IsMatch(name, @"^\p{L}[\p{L}\p{N}_]{0,30}\z")) throw new ArgumentException("Invalid VBA module name.");
        var components = Components();
        int count = components.Int("Count");
        Com? module = null;
        for (int i = 1; i <= count; i++)
        {
            var item = components.Item(i);
            if (item.Text("Name").Equals(name, StringComparison.OrdinalIgnoreCase)) { module = item; break; }
        }
        int type = Opt("module_type") switch { "standard" => 1, "class" => 2, "document" => 100, _ => module?.Int("Type") ?? 1 };
        bool created = module == null;
        if (type is not (1 or 2 or 100) || created && type == 100 || !created && module!.Int("Type") != type)
            throw new ArgumentException("Cannot create a document module or change an existing module type.");
        module ??= components.Object("Add", type);
        Com? code = null;
        string? original = null;
        bool cleared = false;
        try
        {
            if (created) module.Set("Name", name);
            code = module.Object("CodeModule");
            original = SourceCode(code);
            int lines = code.Int("CountOfLines");
            if (lines > 0) code.Call("DeleteLines", 1, lines);
            cleared = true;
            code.Call("AddFromString", source);
            return new { workbook = Workbook, module = name, created, lines = code.Int("CountOfLines"), executed = false };
        }
        catch (Exception failed)
        {
            try
            {
                if (created) components.Call("Remove", module.Raw);
                else if (cleared && code != null)
                {
                    int lines = code.Int("CountOfLines");
                    if (lines > 0) code.Call("DeleteLines", 1, lines);
                    if (!string.IsNullOrEmpty(original)) code.Call("AddFromString", original);
                }
            }
            catch (Exception rollback)
            {
                throw new InvalidOperationException($"VBA edit failed ({failed.Message}). Restore from backup, rollback also failed: {rollback.Message}");
            }
            throw;
        }
    }

    object RunMacro()
    {
        string name = Arg("macro_name"), workbook = Workbook;
        if (!Regex.IsMatch(name, @"^\p{L}[\p{L}\p{N}_]*(?:\.\p{L}[\p{L}\p{N}_]*)?\z"))
            throw new ArgumentException("Use Procedure or Module.Procedure in the pinned workbook.");
        var values = new List<object?> { $"'{workbook.Replace("'", "''")}'!{name}" };
        if (args.TryGetProperty("args", out var parameters)) values.AddRange(parameters.EnumerateArray().Select(Cells.Scalar));
        WorkbookAnchor.RequireActiveForMacro(app);
        var result = app.Call("Run", values.ToArray());
        object? scalar = result is null or string or bool or int or double or decimal or short or DateTime
            ? Cells.Error(result) ?? result : "(non-scalar result)";
        return new { workbook, macro = name, executed = true, result = scalar };
    }
}
