// Local, read-only model access through the user's own logged-in Claude Code. No API key, no settings changes.
using System.Diagnostics;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal sealed record ProcessSpec(string Exe, IReadOnlyList<string> Args, string WorkDir, string Stdin, TimeSpan Timeout);

internal sealed record ProcessResult(int ExitCode, string Stdout, string Stderr);

internal interface IProcessRunner
{
    /// <summary>Runs to completion. Throws TimeoutException after spec.Timeout and OperationCanceledException on ct; both kill the whole process tree.</summary>
    ProcessResult Run(ProcessSpec spec, CancellationToken ct);
}

internal sealed class ProcessRunner : IProcessRunner
{
    public ProcessResult Run(ProcessSpec spec, CancellationToken ct)
    {
        var psi = new ProcessStartInfo(spec.Exe)
        {
            WorkingDirectory = spec.WorkDir, UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
            StandardInputEncoding = new UTF8Encoding(false), StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8,
        };
        foreach (var arg in spec.Args) psi.ArgumentList.Add(arg);
        using var process = Process.Start(psi) ?? throw new InvalidOperationException("process did not start");
        var stdout = process.StandardOutput.ReadToEndAsync();
        var stderr = process.StandardError.ReadToEndAsync();
        // Off-thread, so a child that never reads cannot block past the timeout.
        var input = Task.Run(() =>
        {
            try { process.StandardInput.Write(spec.Stdin); process.StandardInput.Close(); }
            catch (IOException) { }   // the process exited before reading; its exit code explains why
        });
        using var limit = CancellationTokenSource.CreateLinkedTokenSource(ct);
        limit.CancelAfter(spec.Timeout);
        // Waiting for the output readers too means a grandchild holding the pipe open cannot outlive the timeout.
        try { Task.WhenAll(process.WaitForExitAsync(), stdout, stderr, input).Wait(limit.Token); }
        catch (OperationCanceledException)
        {
            try { process.Kill(entireProcessTree: true); } catch (InvalidOperationException) { }
            if (ct.IsCancellationRequested) throw;
            throw new TimeoutException();
        }
        catch (AggregateException e) { throw new IOException("process output was unreadable", e); }
        return new ProcessResult(process.ExitCode, stdout.Result, stderr.Result);
    }
}

internal sealed class ClaudeCli(IProcessRunner? runner = null, Func<string?>? find = null, TimeSpan? timeout = null) : ILlmClient
{
    const string ImageName = "slide.png";
    readonly IProcessRunner run = runner ?? new ProcessRunner();
    readonly Func<string?> locate = find ?? Agent.Find;
    readonly TimeSpan limit = timeout ?? TimeSpan.FromSeconds(120);

    public bool Available => locate() != null;

    /// <summary>
    /// Fixed read-only call: non-interactive, JSON result, nothing persisted, no MCP servers, unlisted tools denied.
    /// Text calls get no tools at all. Image calls get the Read tool, allowed for the single PNG only: a bare
    /// "--allowedTools Read" was measured to let the model read any file on the machine (/etc/hosts), the scoped rule does not.
    /// </summary>
    public static IReadOnlyList<string> BuildArgs(bool withImage, string? imageDir)
    {
        List<string> args = ["-p", "--output-format", "json", "--no-session-persistence", "--permission-mode", "dontAsk", "--strict-mcp-config"];
        if (!withImage) return [.. args, "--tools", ""];
        if (string.IsNullOrEmpty(imageDir)) throw new ArgumentException("An image call needs its directory.", nameof(imageDir));
        return [.. args, "--tools", "Read", "--allowedTools", $"Read(./{ImageName})", "--add-dir", imageDir];
    }

    public string Complete(string system, string prompt, string? imagePath, CancellationToken ct)
    {
        string cli = locate() ?? throw new LlmUnavailableException("Claude Code was not found on this computer.");
        if (imagePath != null && !string.Equals(Path.GetExtension(imagePath), ".png", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Only a PNG image can be attached.", nameof(imagePath));
        // A fresh empty directory is the working directory, so no project instructions or stray files are in reach.
        string work = Path.Combine(Path.GetTempPath(), "ppt-llm-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(work);
        try
        {
            if (imagePath != null)
            {
                File.Copy(imagePath, Path.Combine(work, ImageName));
                prompt += $"\n\nThe image to examine is {ImageName} in the current directory. Open it with the Read tool.";
            }
            var args = new List<string>(BuildArgs(imagePath != null, work)) { "--system-prompt", system };
            bool script = cli.EndsWith(".js", StringComparison.OrdinalIgnoreCase);
            if (script) args.Insert(0, cli);
            ProcessResult result;
            try { result = run.Run(new ProcessSpec(script ? "node" : cli, args, work, prompt, limit), ct); }
            catch (TimeoutException) { throw new LlmUnavailableException($"Claude Code did not answer within {limit.TotalSeconds:0} seconds."); }
            catch (Exception e) when (e is not (OperationCanceledException or LlmUnavailableException))
            { throw new LlmUnavailableException("Claude Code could not be run.", e); }
            return Reply(result);
        }
        finally { try { Directory.Delete(work, recursive: true); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { } }
    }

    static string Reply(ProcessResult r)
    {
        var json = ParseJson(r.Stdout);
        string text = json?["result"]?.ToString() ?? "";
        if (r.ExitCode != 0 || json == null || (json["is_error"] is JsonValue flag && flag.TryGetValue<bool>(out var failed) && failed))
        {
            string why = string.IsNullOrWhiteSpace(text) ? r.Stderr : text;
            why = string.Join(' ', why.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
            throw new LlmUnavailableException($"Claude Code failed (exit {r.ExitCode}). {(why.Length > 200 ? why[..200] : why)}".Trim());
        }
        return string.IsNullOrWhiteSpace(text) ? throw new LlmUnavailableException("Claude Code returned an empty reply.") : text;
    }

    /// <summary>The whole output, or its last line when the CLI printed notices before the JSON result.</summary>
    static J? ParseJson(string stdout)
    {
        var lines = stdout.Trim().Split('\n', StringSplitOptions.RemoveEmptyEntries);
        foreach (var candidate in new[] { stdout.Trim(), lines.LastOrDefault() ?? "" })
        {
            try { if (JsonNode.Parse(candidate) is J o) return o; }
            catch (JsonException) { }
        }
        return null;
    }
}
