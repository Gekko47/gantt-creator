namespace GanttCreator.Office;

/// <summary>Timestamp boundaries of one refresh, for the diagnostic timing line.</summary>
/// <param name="Started">When the pipeline started.</param>
/// <param name="Read">After the table/configuration reads.</param>
/// <param name="Validated">After row validation.</param>
/// <param name="WorksheetWrites">After the outline, duration, StyleKey and row-height writes.</param>
/// <param name="Measured">After the panel measurement.</param>
/// <param name="Built">After the scene was built and translated.</param>
/// <param name="Written">After the reconciliation completed.</param>
internal readonly record struct RefreshTimings(
    long Started,
    long Read,
    long Validated,
    long WorksheetWrites,
    long Measured,
    long Built,
    long Written);

/// <summary>
/// Timestamp boundaries of one refresh at sub-phase granularity (R4.10).
/// </summary>
/// <param name="Started">When the pipeline started.</param>
/// <param name="TableRead">After the table read.</param>
/// <param name="ConfigRead">After the configuration read.</param>
/// <param name="Guard">After the protection guard.</param>
/// <param name="Columns">After the column presentation check.</param>
/// <param name="Identity">After identity repair (and its conditional re-read).</param>
/// <param name="Types">After type normalisation (and its conditional re-read).</param>
/// <param name="Validated">After row validation.</param>
/// <param name="Report">After validation reporting and the all-invalid branch.</param>
/// <param name="Outline">After the outline write.</param>
/// <param name="Duration">After the Duration write.</param>
/// <param name="StyleKey">After the StyleKey write.</param>
/// <param name="Heights">After row-height normalisation.</param>
/// <param name="Grid">After the panel measurement.</param>
/// <param name="Request">After the scene-request composition.</param>
/// <param name="Built">After the scene build and translation.</param>
/// <param name="ReconcileStarted">Before the first shape mutation.</param>
/// <param name="Written">After the reconciliation completed.</param>
internal readonly record struct PhaseTimings(
    long Started,
    long TableRead,
    long ConfigRead,
    long Guard,
    long Columns,
    long Identity,
    long Types,
    long Validated,
    long Report,
    long Outline,
    long Duration,
    long StyleKey,
    long Heights,
    long Grid,
    long Request,
    long Built,
    long ReconcileStarted,
    long Written);
