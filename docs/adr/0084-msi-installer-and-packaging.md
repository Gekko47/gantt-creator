# ADR-0084 — The commercial installer is a WiX v6 per-machine MSI under Program Files

- **Status**: Accepted (owner decisions 2026-12-09; implementation **planned**, not started)
- **Date**: 2026-12-09
- **Work items**: R12.1 (`docs/work-items/R12.1-msi-feasibility-spikes.md`), R12.2 (`docs/work-items/R12.2-wix-msi-packaging.md`)
- **Phase**: 12, the post-R11.4 commercial track. This ADR does **not** change R10.2–R10.8, does not change the R11.4 technical release, and adds no product dependency.

## Context

The technical release (R10.2–R11.4) ships a packaged XLL and a documented
per-user install procedure (R10.4, OD4 option (c), route (a) the user-opened
stable `current`-folder XLL). The owner has agreed a **one-company commercial
sale after R11.4**, which needs a machine-wide installer the customer's IT can
deploy, sign and manage. The questions this ADR answers are: what tool builds
the installer, what shape it takes, how its identity survives upgrades, how
determinism is preserved, how the .NET runtime is required, and how the first
installer migrates from the per-user layout.

Facts established before this decision (recorded 2026-12-09; vendor claims to be
re-verified at implementation):

- WiX v5/v6 can emit a real MSI and builds on the current .NET SDK. WiX is a
  **build-only** MS-licensed dependency; it adds nothing to the shipped product.
- The recommended shape is a per-machine MSI under `%ProgramFiles%`, a stable
  `UpgradeCode`, a fixed `ProductCode` per version, `MajorUpgrade` after
  `InstallExecute`, the signed XLL inside the signed MSI, and a protected
  runtime prerequisite.
- The first MSI over the current **per-user** layout is a **migration**, not an
  MSI major upgrade: an MSI major upgrade only applies once a machine already
  carries a per-machine MSI registration.

## Decision

**D1 — WiX v6 is the build-only installer tool.** The MSI is authored with WiX
v6, pinned to an exact version in the build tooling record. It is not a
production package, is not referenced by any project, and is not a shipped
component. The SBOM and third-party notices continue to describe the **shipped**
inventory (R10.7); the WiX version and licence are recorded as build tooling.

**D2 — One per-machine MSI under `%ProgramFiles%`.** The add-in installs once
per machine, in the standard Program Files location for the product, for all
users. No per-user commercial install path is offered in v1; the per-user
procedure remains the technical release's procedure only.

**D3 — Stable `UpgradeCode`, fixed `ProductCode` per release version,
`MajorUpgrade` after `InstallExecute`.** The `UpgradeCode` identifies the
product line and is written once. The `ProductCode` is fixed per release
version and is a recorded release input: a rebuild of the same version either
reproduces the same `ProductCode` or the deliberate change is recorded. The
`MajorUpgrade` is scheduled after `InstallExecute` so the old version's files
are removed within the same transaction.

**D4 — The signed XLL ships inside the signed MSI.** The XLL is signed **before**
the MSI is built; the MSI is signed **after** it is built. Both are timestamped,
both are verified, and both SHA-256 hashes are recorded with the release. A
failure at either verification stops the build.

**D5 — Runtime prerequisite is a launch condition plus an IT-deployed .NET 10
Desktop Runtime.** The MSI refuses to install when the runtime is absent, with
one actionable sentence, before any file is written. A Burn bundle is **not**
used in v1 unless R12.1/S2 proves it necessary; a proof must name what the
launch condition cannot do, and the change is a proposed amendment to this ADR,
not a silent implementation.

**D6 — R10.2 determinism is amended for the MSI by a recorded variance.** Two
clean MSI builds are not assumed byte-identical. R12.1/S3 records the differing
fields; the accepted outcome is either a **variance allowlist** naming those
fields or **payload-only hashing** with the MSI hash recorded as evidence but
not compared byte-for-byte. The XLL and payload checksum contract stays strict;
this decision relaxes only the MSI envelope, and only as far as S3 measures.

**D7 — The first MSI is a migration from the R10.4 per-user layout.** The
installer detects the old per-user footprint and refuses with a documented
removal step; the customer removes the old install and then installs the MSI.
No claim is made that the MSI upgrades the per-user install. Once a machine has
a per-machine MSI, later versions use D3's `MajorUpgrade`.

**D8 — The licence record is not an MSI component.** No `Component`, `File`,
`RemoveFile` or registry entry owns the `%ProgramData%` licence record
(ADR-0085). An install, upgrade or uninstall neither creates nor deletes it.

## Consequences

- The commercial artifact gains a machine-wide install, an upgrade identity and
  a runtime prerequisite the customer's IT must satisfy. The technical release
  is unchanged: R11.4 still ships the XLL and its evidence set.
- `ProductCode` becomes a per-release input that must be updated deliberately;
  the build fails when the version changes without it. This is a small release
  discipline cost that buys correct upgrade behaviour.
- WiX enters the build tooling inventory, not the shipped SBOM. A future reader
  must not read "no new dependency" as "no new tool".
- The MSI cannot be declared byte-identical without S3's measurement. The
  release evidence states which of the two determinism forms was accepted.
- The first commercial install requires a documented removal step on any
  machine that used the per-user layout. That step is a migration cost, paid
  once.
- MSI downgrade is not applied by default; rollback is uninstall-then-install
  of the previous MSI (ADR-0086 D5).

## Alternatives considered

- **A self-extracting EXE installer.** Rejected for v1: it has no MSI identity,
  no `MajorUpgrade` contract and no standard enterprise deployment story. An
  open-source self-signed EXE variant remains a deferred option (ADR-0086 D6).
- **A Burn bundle in v1.** Rejected unless R12.1/S2 proves the launch condition
  insufficient: a bundle adds a second installer engine and a second failure
  surface for a runtime the customer's IT can deploy once.
- **Per-user MSI.** Rejected: the sale is one company with IT-managed machines;
  a machine-wide install is the requirement, and a per-user commercial package
  would re-create the layout this ADR migrates away from.
- **Byte-identical MSI as a release gate.** Rejected as an unmeasured
  assumption: MSI envelope fields are not all under the payload's control. The
  measured alternative is D6's allowlist or payload-only hashing.
- **Shipping the MSI unsigned.** Rejected: an unsigned MSI cannot be deployed
  under the customer's trust policy and provides no publisher identity
  (ADR-0087).
