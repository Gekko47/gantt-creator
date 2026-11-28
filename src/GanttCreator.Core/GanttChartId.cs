using System.Globalization;

namespace GanttCreator.Core;

/// <summary>
/// The durable identity of one Gantt chart sheet (ADR-0078 D2).
/// </summary>
/// <remarks>
/// <para>
/// The workbook text is either the sentinel <see cref="DefaultValue"/> or
/// <c>C-</c> followed by 32 lowercase hexadecimal digits (a <see cref="Guid"/>
/// in <c>"N"</c> form). The leading letter keeps Excel from coercing the stored
/// value to a number or a formula, and the lowercase form is the only form this
/// type accepts, because the value is machine-written: accepting a second
/// spelling would let two identities differ only by case.
/// </para>
/// <para>
/// <b>Absence means the default chart.</b> A workbook that has never duplicated
/// a chart carries no identifier at all, so the first chart needs no stored
/// value and no existing workbook is rewritten (owner default, 2026-11-28).
/// The sentinel exists so a caller can hold "the default chart" without a null.
/// </para>
/// <para>
/// Matching is ordinal on the trimmed text and never throws from
/// <see cref="TryParse"/>, mirroring <see cref="GanttRowId"/>.
/// </para>
/// </remarks>
public sealed class GanttChartId : IEquatable<GanttChartId>
{
    /// <summary>The constant prefix that opens every generated identifier.</summary>
    public const string Prefix = "C-";

    /// <summary>The exact length of every generated identifier's workbook text.</summary>
    public const int TextLength = 34;

    /// <summary>
    /// The stored-value-free identity of the one chart a workbook had before it
    /// could hold several. Never written to a worksheet.
    /// </summary>
    public const string DefaultValue = "default";

    private GanttChartId(string value)
    {
        Value = value;
    }

    /// <summary>Gets the identity of the workbook's first chart.</summary>
    /// <value>The shared sentinel whose <see cref="Value"/> is <see cref="DefaultValue"/>.</value>
    public static GanttChartId Default { get; } = new(DefaultValue);

    /// <summary>Gets the exact workbook text of the identifier.</summary>
    public string Value { get; }

    /// <summary>Gets whether this identity is the default chart's.</summary>
    public bool IsDefault => string.Equals(Value, DefaultValue, StringComparison.Ordinal);

    /// <summary>
    /// Generates a new unique chart identifier.
    /// </summary>
    /// <returns>A new identifier that is distinct from every previously generated one.</returns>
    public static GanttChartId New()
    {
        string token = Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture);
        return new GanttChartId(Prefix + token);
    }

    /// <summary>
    /// Parses workbook text into an identifier.
    /// </summary>
    /// <param name="text">The workbook text to parse.</param>
    /// <returns>The parsed identifier.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="text"/> is null.</exception>
    /// <exception cref="FormatException">Thrown when <paramref name="text"/> is not a well-formed identifier.</exception>
    public static GanttChartId Parse(string? text)
    {
        ArgumentNullException.ThrowIfNull(text);

        return TryParse(text, out GanttChartId? id) && id is not null
            ? id
            : throw new FormatException($"'{text}' is not a valid Gantt chart identifier.");
    }

    /// <summary>
    /// Tries to parse workbook text into an identifier. Matching is ordinal on the
    /// trimmed text: no case-folding, no whitespace rewriting, no guessing.
    /// Never throws.
    /// </summary>
    /// <param name="text">The workbook text to parse.</param>
    /// <param name="id">The parsed identifier when the method returns <see langword="true"/>.</param>
    /// <returns><see langword="true"/> when the text is a well-formed identifier.</returns>
    public static bool TryParse(string? text, out GanttChartId? id)
    {
        id = null;
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }

        string trimmed = text.Trim();
        if (string.Equals(trimmed, DefaultValue, StringComparison.Ordinal))
        {
            id = Default;
            return true;
        }

        if (trimmed.Length != TextLength
            || !trimmed.StartsWith(Prefix, StringComparison.Ordinal))
        {
            return false;
        }

        for (int index = Prefix.Length; index < trimmed.Length; index++)
        {
            char character = trimmed[index];
            bool isLowerHex = character is (>= '0' and <= '9') or (>= 'a' and <= 'f');
            if (!isLowerHex)
            {
                return false;
            }
        }

        id = new GanttChartId(trimmed);
        return true;
    }

    /// <inheritdoc />
    public bool Equals(GanttChartId? other) =>
        other is not null && string.Equals(Value, other.Value, StringComparison.Ordinal);

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is GanttChartId other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() => StringComparer.Ordinal.GetHashCode(Value);

    /// <inheritdoc />
    public override string ToString() => Value;
}
