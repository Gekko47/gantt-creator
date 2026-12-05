# ADR-0082 — The pasted PowerPoint group is left at its natural size and paste origin

- **Status**: Accepted
- **Date**: 2026-12-05
- **Supersedes**: D-R7.4 (the R7.4 slide fit and its route (a))
- **Schema**: unchanged

## Context

R7.4 fitted and centred the pasted group: one uniform scale filled the slide inside a
scene-space margin, applied as one absolute box write. Its measured scales on the reference
chart were 1.43, 1.91 and 2.39, so every transfer upscaled the editable. The owner's report
(2026-12-05) is that the upscale is unwanted: the transfer should paste and verify, and leave
the group as PowerPoint pasted it.

The paste verification (R7.3) and the failure/cleanup policy (R7.5) do not depend on the fit.
The only consumers of the fit are the placement port, the placement stage, the adapter's box
write, the mapper's placement arm, the command's step, and the Core fit types.

## Decision

1. The transfer performs no `Left`, `Top`, `Width` or `Height` write after
   `PasteSpecial(ppPasteShape)` succeeded and was validated.
2. The pasted group stays at PowerPoint's paste origin, at its natural size.
3. `SlideFit`, `SlidePlacement`, `IPowerPointPlacementPort`, `PowerPointPlacementStage`, the
   adapter's `ReadSlideSize`/`ApplyPlacement`, the mapper's `MapPlacement`, and the command's
   placement port, refusal and step are removed.
4. Paste validation, the target decision, the residue cleanup and the failure taxonomy are
   unchanged. `FindGroupById` stays because the residue delete uses it.
5. The transfer's success result reports the validated paste envelope. No production reader
   consumes `StagingTransferResult.PlacedBounds`; the envelope is the natural pasted size.
6. This is a removal, not a cap. A future size rule is a new decision.

## Consequences

- The chart no longer fills or centres on the slide; the user sizes or positions it in
  PowerPoint, which is the editable-document behaviour the transfer already promises.
- A 4:3 chart no longer receives a downscale, so its composition text overflow is no longer
  reduced by the transfer. That residue is unchanged by this decision and remains a
  composition question.
- The R7.4 geometry matrix, route probe, and per-size fit gate are withdrawn with the fit.
  The paste prerequisites and evidence stand.
- The live gate now asserts natural size at the paste origin, editability, and zero residue.
- The `SendToPowerPointCommand` success sentence is unchanged (count-only).

## Alternatives rejected

- **Keep the fit but cap the scale at 1.** This is not the requested removal; it is a new
  rule with its own tests and decision.
- **Keep the move, drop the resize.** This would still need the slide size and a position
  policy, and the owner asked to remove the scale-up process, not to re-centre it.
- **Keep the fit behind a setting.** An unrequested product surface; the owner asked for
  removal.
