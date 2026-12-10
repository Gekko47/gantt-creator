using GanttCreator.Core.ConfigIntegrity;

namespace GanttCreator.Core.Tests;

/// <summary>
/// R9.4 Option C: a strictly proven duplicate is <see cref="ConfigRepairClassification.Repairable"/>,
/// never <see cref="ConfigRepairClassification.Refuse"/>, while every other ownership finding keeps
/// its existing refuse classification.
/// </summary>
public sealed class ConfigIntegrityRepairableTests
{
    private static ConfigIntegrityFinding Duplicate(string shapeName) =>
        new(
            ConfigIntegrityFindingKind.OwnedShapeDuplicate,
            $"The shape named '{shapeName}' is a copied duplicate.",
            ShapeName: shapeName);

    [Fact]
    public void An_owned_shape_duplicate_is_classified_repairable_not_refused()
    {
        ConfigIntegrityFinding duplicate = Duplicate("1:Bar (2)");

        Assert.Equal(ConfigRepairClassification.Repairable, ConfigIntegrityPlan.Classify(duplicate));
        Assert.NotEqual(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(duplicate));
    }

    [Fact]
    public void An_owned_shape_without_a_valid_tag_keeps_its_refuse_classification()
    {
        ConfigIntegrityFinding damaged = new(
            ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag,
            "damaged",
            ShapeName: "1:Bar");

        Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(damaged));
    }

    [Fact]
    public void A_plan_with_a_duplicate_and_no_refusal_reports_no_refused_findings()
    {
        ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(
            [Duplicate("1:Bar (2)"), new ConfigIntegrityFinding(
                ConfigIntegrityFindingKind.IdentityDamage,
                "identity")]);

        Assert.Empty(plan.RefusedFindings);
        _ = Assert.Single(plan.RepairableFindings);
        _ = Assert.Single(plan.ConfirmRequiredFindings);
    }

    [Fact]
    public void A_plan_with_a_duplicate_and_a_refused_finding_still_refuses()
    {
        ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(
            [Duplicate("1:Bar (2)"), new ConfigIntegrityFinding(
                ConfigIntegrityFindingKind.SecondHelperSheet,
                "extra")]);

        ConfigIntegrityFinding refused = Assert.Single(plan.RefusedFindings);
        Assert.Equal(ConfigIntegrityFindingKind.SecondHelperSheet, refused.Kind);
        _ = Assert.Single(plan.RepairableFindings);
    }

    [Fact]
    public void The_repairable_findings_projection_returns_only_duplicates()
    {
        ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(
            [
                Duplicate("1:Bar (2)"),
                Duplicate("1:Bar (3)"),
                new ConfigIntegrityFinding(
                    ConfigIntegrityFindingKind.IdentityDamage,
                    "identity"),
                new ConfigIntegrityFinding(
                    ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag,
                    "damaged",
                    ShapeName: "1:Bar"),
            ]);

        Assert.Equal(
            ["1:Bar (2)", "1:Bar (3)"],
            plan.RepairableFindings.Select(finding => finding.ShapeName));
    }
}
