# ADR-0086 — Commercial distribution is a self-signed, customer-trusted MSI delivered through an authenticated channel

- **Status**: Accepted (owner decisions 2026-12-09; implementation **planned**, not started)
- **Date**: 2026-12-09
- **Work items**: R12.3 (`docs/work-items/R12.3-commercial-signing-distribution.md`), R12.5 (`docs/work-items/R12.5-commercial-release-handover.md`)
- **Phase**: 12, the post-R11.4 commercial track. Does not change R10.3's hook or the R11.4 technical release.

## Context

A one-company sale needs the customer to receive, install and later update a
signed artifact through a channel their IT can use. The owner has ruled out a
public certificate for this sale, and the product's offline invariant rules out
an in-app update service. The open questions are therefore: how the artifact is
trusted, how it is delivered, how updates are applied, and how a bad release is
rolled back.

Facts established before this decision (recorded 2026-12-09):

- There is **no Microsoft-signed MSI programme**. The Microsoft Store re-signs
  MSIX/AppX only; an MSI/EXE must be publisher-signed with a CA-trusted
  certificate. AppSource/Microsoft Marketplace publishes Office web add-ins
  only, not XLL/COM add-ins.
- Private repository release assets require **authentication**, so the customer
  needs a share or an authenticated download.
- An in-app HTTP update check would violate the offline invariant.
- R10.3 records that no signing hook exists yet and that the public certificate
  is a deferred release blocker (L22, D-G5).

## Decision

**D1 — Self-signed signing plus customer-deployed trust for the first sale.** The
XLL and the MSI are signed with a **self-signed** certificate whose subject names
the vendor. The customer's IT deploys that certificate as a trust anchor through
its own mechanism (GPO, Intune, or a documented `certutil` procedure). The
certificate and its private key stay outside the repository and outside the MSI.

**D2 — Self-signed trust is vendor-specific, not public.** A self-signed
signature does not make the product publicly trusted and cannot close L22.
Phase 12's scope is a customer that can deploy its own trust; a public release
still requires a publicly trusted certificate and is a separate decision.

**D3 — Updates are MSI-only and never in-app.** A new version is a new signed
MSI with its own `ProductCode` and the same `UpgradeCode` (ADR-0084 D3). There
is **no in-app update check**, no background network call, no telemetry and no
update service. The offline invariant is unchanged.

**D4 — The update channel is a private repository link or a web host/direct
share, recorded at implementation.** Because private repository release assets
require authentication, the customer receives either an authenticated download
or a share they can reach. The exact channel is an implementation choice
recorded by R12.3; naming it here would freeze a commercial detail that has not
been agreed.

**D5 — Rollback is uninstall-then-install of the previous MSI.** MSI downgrade
is not applied by default, so the channel keeps the previous signed MSI and its
hashes, and the rollback is documented and rehearsed. A rollback never touches a
delivered `%ProgramData%` licence record (ADR-0085 D3).

**D6 — An open-source self-signed EXE variant is deferred, not v1.** If the
product later moves to an open-source or self-service distribution model, a
self-signed EXE variant is a possible path. It is recorded as a **future
option**, not built, and not referenced by the commercial release.

**D7 — Store/MSIX is deferred.** See ADR-0087 D4.

## Consequences

- The customer's IT owns the trust deployment. That is a real onboarding step
  and a documented prerequisite, not a hidden assumption.
- A customer who does not deploy the trust sees an untrusted-publisher
  experience. R12.3 records that state rather than claiming it away.
- Delivery is pull-based: the customer downloads a new MSI from the recorded
  channel. There is no push notification and no automatic update, by design.
- Rollback has a manual uninstall step. That cost is accepted in exchange for a
  simple, auditable update path.
- The public-release limitation L22 stays open and unchanged; this ADR does not
  weaken it.

## Alternatives considered

- **A public OV or Artifact Signing certificate for the first sale.** Deferred:
  cost, eligibility and lead time were researched by R10.3, and the owner chose
  self-signed for this sale (D-12.2). It remains the route for any public
  distribution.
- **An in-app updater that checks a URL.** Rejected: it violates the offline
  invariant and adds an availability dependency to a desktop tool.
- **Publishing release assets in a public repository.** Rejected for the
  commercial artifact: it exposes the signed binaries to anyone and removes the
  authentication boundary the sale assumes.
- **A Microsoft Store/MSIX package.** Rejected for v1: the Store is the only
  Microsoft re-signing route, and it applies to MSIX/AppX, not this XLL/MSI
  product. It is revisited only if "Microsoft-signed" becomes a hard
  requirement (ADR-0087 D4).
- **Shipping the previous MSI as a patched "latest" build.** Rejected: it
  destroys version identity and the `ProductCode`/`UpgradeCode` contract.
