using J = System.Text.Json.Nodes.JsonObject;

internal enum OpticalOutcomeKind { Applied, GeometryOnly, PreviewOnly, Overload, Stale, Cancelled, Failed }

/// <param name="Plan">Final suggested state (kept for HITL exit 1). Null when nothing was solved.</param>
/// <param name="Visual">reviewed | partial:hints_unsatisfied | skipped:&lt;reason&gt;</param>
internal sealed record OpticalOutcome(OpticalOutcomeKind Kind, string Visual, Plan? Plan, OverloadCard? Card, int Rounds, string Message, WriteBack? Written = null);

internal sealed record OpticalRequest(int SlideIndex, bool OriginalReadOnly, bool ConsentUpload, Constraints? Constraints = null, int MaxCriticRounds = 3);

/// <summary>
/// Deep Pass orchestration: shadow clone -> geometry solve -> visual review -> one-shot apply.
/// Everything here is COM-free. COM is reached only through the injected boundary interfaces.
/// Hard rules: overload and every non-apply outcome write NOTHING to the pinned deck; the upload of a
/// render needs this turn's explicit consent; the temp PNG is deleted after its single review.
/// </summary>
internal sealed class OpticalPipeline(
    IShadowCloner cloner, ISlideRenderer renderer, ISlideWriter writer, ILlmClient? llm,
    Func<Slide2D> readLive, Func<bool> isStale, Action<OpticalProgress> progress, string tempRoot)
{
    void Step(OpticalStage s, string state, string detail = "") => progress(new OpticalProgress(s, state, detail));

    public OpticalOutcome Run(OpticalRequest req, CancellationToken ct)
    {
        string? shadow = null;
        OpticalStage stage = OpticalStage.ShadowClone;
        try
        {
            Step(stage, "running");
            shadow = cloner.Clone(ct);
            var original = ShadowDeck.ReadSlide(shadow, req.SlideIndex);
            Step(stage, "done");
            ct.ThrowIfCancellationRequested();

            stage = OpticalStage.GeometrySolve;
            Step(stage, "running");
            var limits = req.Constraints ?? Constraints.Default(original.Width, original.Height);
            var solved = LayoutSolver.Solve(original, limits, new SolverOptions());
            if (!solved.Solved)
            {
                // HITL exit 2: circuit breaker. Nothing has been or will be written to the pinned deck.
                Step(stage, "failed", "overload");
                Step(OpticalStage.VisualReview, "skipped", "overload");
                Step(OpticalStage.Apply, "skipped", "overload");
                return new OpticalOutcome(OpticalOutcomeKind.Overload, "skipped:overload", null, solved.Overload, 0, "信息密度过高，已停止，原稿未改动。");
            }
            var plan = solved.Plan;
            Step(stage, "done", $"{plan.Moves.Count} moves");
            ct.ThrowIfCancellationRequested();

            stage = OpticalStage.VisualReview;
            string visual = VisualSkipReason(req) ?? "reviewed";
            int rounds = 0;
            if (visual != "reviewed") Step(stage, "skipped", visual);
            else
            {
                Step(stage, "running");
                (plan, visual, rounds) = ReviewLoop(shadow, original, limits, plan, req, ct);
                Step(stage, visual == "reviewed" ? "done" : "skipped", visual);
            }

            stage = OpticalStage.Apply;
            if (req.OriginalReadOnly)
            {
                Step(stage, "skipped", "read_only_original");
                return new OpticalOutcome(OpticalOutcomeKind.PreviewOnly, visual, plan, null, rounds, "原件只读：已计算几何方案但未写入。");
            }
            Step(stage, "running");
            ct.ThrowIfCancellationRequested();
            if (isStale() || !PlanOps.SameSlide(original, readLive()))
            {
                Step(stage, "failed", "stale");
                return new OpticalOutcome(OpticalOutcomeKind.Stale, visual, plan, null, rounds, "演算期间绑定或当前页已变化，已放弃写入。");
            }
            var written = writer.Apply(plan, ct);
            var expected = PlanOps.Apply(original, plan);
            if (!written.Verified || !PlanOps.SameSlide(expected, new Slide2D(original.Width, original.Height, written.Actual)))
            {
                Step(stage, "failed", "readback");
                return new OpticalOutcome(OpticalOutcomeKind.Failed, visual, plan, null, rounds, "写回后读回与方案不一致：" + written.Detail, written);
            }
            Step(stage, "done");
            var kind = visual == "reviewed" || visual.StartsWith("partial") ? OpticalOutcomeKind.Applied : OpticalOutcomeKind.GeometryOnly;
            return new OpticalOutcome(kind, visual, plan, null, rounds, kind == OpticalOutcomeKind.Applied ? "已应用。" : "已按几何规则应用，未做视觉评审。", written);
        }
        catch (OperationCanceledException)
        {
            Step(stage, "failed", "cancelled");
            return new OpticalOutcome(OpticalOutcomeKind.Cancelled, "skipped:cancelled", null, null, 0, "已取消，原稿未改动。");
        }
        catch (Exception e) when (e is IOException or InvalidOperationException or ArgumentException or FormatException or UnauthorizedAccessException)
        {
            Step(stage, "failed", e.GetType().Name);
            return new OpticalOutcome(OpticalOutcomeKind.Failed, "skipped:error", null, null, 0, "失败：" + e.Message);
        }
        finally
        {
            if (shadow != null) try { File.Delete(shadow); } catch (IOException) { }
        }
    }

    string? VisualSkipReason(OpticalRequest req) =>
        req.OriginalReadOnly ? "skipped:read_only_original"
        : !req.ConsentUpload ? "skipped:no_consent"
        : llm is not { Available: true } ? "skipped:llm_unavailable" : null;

    (Plan plan, string visual, int rounds) ReviewLoop(string shadow, Slide2D original, Constraints limits, Plan plan, OpticalRequest req, CancellationToken ct)
    {
        var current = PlanOps.Apply(original, plan);
        int rounds = 0;
        while (rounds < req.MaxCriticRounds)
        {
            ct.ThrowIfCancellationRequested();
            rounds++;
            string dir = Path.Combine(tempRoot, "render-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            string png = Path.Combine(dir, "slide.png");
            CriticVerdict verdict;
            try
            {
                ShadowDeck.ApplyPlan(shadow, req.SlideIndex, PlanOps.Diff(original, current));
                renderer.RenderPng(shadow, req.SlideIndex, png, ct);
                verdict = VlmCritic.ReviewAndDelete(llm!, png, current, ct);
            }
            catch (Exception e) when (e is LlmUnavailableException or VlmCritic.CriticFormatException)
            {
                VlmCritic.Delete(png);
                return (PlanOps.Diff(original, current), "skipped:" + (e is LlmUnavailableException ? "llm_unavailable" : "critic_format"), rounds);
            }
            if (verdict.Pass) return (PlanOps.Diff(original, current), "reviewed", rounds);
            // Negative feedback: re-solve from what was just reviewed. Hard constraints always win over hints.
            var next = LayoutSolver.Solve(current, limits, new SolverOptions(), verdict.Hints);
            if (!next.Solved || next.Plan.Moves.Count == 0) return (PlanOps.Diff(original, current), "partial:hints_unsatisfied", rounds);
            current = PlanOps.Apply(current, next.Plan);
        }
        return (PlanOps.Diff(original, current), "partial:hints_unsatisfied", rounds);
    }
}
