using GanttCreator.Core.ConfigIntegrity;

namespace GanttCreator.Office;

/// <summary>Why a configuration integrity check could not inspect the workbook.</summary>
public enum ConfigIntegrityCheckRefusalReason
{
    /// <summary>No active workbook was supplied by Excel.</summary>
    NoActiveWorkbook = 0,
}

/// <summary>The typed result of one read-only configuration integrity check.</summary>
public sealed record ConfigIntegrityCheckOutcome(
    IReadOnlyList<ConfigIntegrityFinding> Findings,
    ConfigIntegrityCheckRefusalReason? Refusal)
{
    private static readonly IReadOnlyList<ConfigIntegrityFinding> _empty = [];

    /// <summary>
    /// The shape observations the duplicate proof consumes, in the host's collection order.
    /// </summary>
    /// <remarks>
    /// The observations include every shape whose alternative text carries the ownership prefix
    /// and every shape whose name could be one the add-in owns, even when its alternative text is
    /// blank, so the classifier can see both the valid survivor and the damaged member. A shape
    /// whose alternative text is a user description without the prefix is omitted. Empty when no
    /// chart worksheet was scanned or no active workbook exists.
    /// </remarks>
    public IReadOnlyList<ShapeOwnershipObservation> ShapeObservations { get; init; } = [];

    /// <summary>Creates a successful check result.</summary>
    /// <param name="findings">All findings in deterministic order.</param>
    /// <param name="shapeObservations">The shape observations, in host collection order.</param>
    /// <returns>The successful result.</returns>
    public static ConfigIntegrityCheckOutcome Ok(
        IReadOnlyList<ConfigIntegrityFinding> findings,
        IReadOnlyList<ShapeOwnershipObservation>? shapeObservations = null) =>
        new(findings, null) { ShapeObservations = shapeObservations ?? [] };

    /// <summary>Creates a no-active-workbook refusal.</summary>
    /// <returns>The typed refusal.</returns>
    public static ConfigIntegrityCheckOutcome NoActiveWorkbook() =>
        new(_empty, ConfigIntegrityCheckRefusalReason.NoActiveWorkbook);
}

/// <summary>Read-only configuration integrity checker over the active workbook.</summary>
public interface IConfigIntegrityChecker
{
    /// <summary>Checks the active workbook without mutating it.</summary>
    /// <returns>All detected findings or a typed refusal.</returns>
    ConfigIntegrityCheckOutcome Check();
}
