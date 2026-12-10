# ADR-0087 — The commercial signing route is self-signed first; public and Store routes are deferred

- **Status**: Accepted (owner decisions 2026-12-09; implementation **planned**, not started)
- **Date**: 2026-12-09
- **Work item**: R12.3 (`docs/work-items/R12.3-commercial-signing-distribution.md`)
- **Related**: ADR-0084 (the MSI), ADR-0085 (the licence), ADR-0086 (distribution and updates), R10.3 (`docs/work-items/R10.3-code-signing.md`), `docs/KNOWN-LIMITATIONS.md` L22.

## Context

The commercial track needs a publisher signature the customer can verify. Four
routes exist, and the choice depends on who the customer is and what trust they
can deploy:

1. **Self-signed certificate** with customer-deployed trust.
2. **Public OV certificate** (organisation-validated), CA-trusted.
3. **Microsoft Artifact Signing** (formerly Trusted Signing), a managed public
   route with its own eligibility rules.
4. **Microsoft Store/MSIX**, which is the only Microsoft re-signing route.

Facts established before this decision (recorded 2026-12-09; vendor claims to be
re-verified at procurement):

- There is **no Microsoft-signed MSI programme**. The Microsoft Store re-signs
  **MSIX/AppX only**; an MSI/EXE must be publisher-signed with a CA-trusted
  certificate.
- AppSource/Microsoft Marketplace publishes **Office web add-ins only**, not
  XLL/COM add-ins.
- R10.3 records the researched public routes: Artifact Signing Basic (SignTool
  plus dlib, subject to Microsoft's published eligibility) or a traditional OV
  certificate (hardware token/HSM mandatory). **EV is not recommended**: it
  costs more and no longer bypasses SmartScreen since 2024.
- A self-signed signature **cannot** close the public Trust Center gate (L22).
- The sale is to **one company** that can deploy its own trust anchor.

## Decision

**D1 — Self-signed first.** The commercial v1 is signed with a **self-signed**
certificate, and the customer's IT deploys the trust anchor. The signing order
and evidence are fixed by ADR-0084 D4: sign the XLL, build the MSI, sign the
MSI, timestamp and verify both, record both SHA-256 hashes.

**D2 — Public OV and Artifact Signing are deferred, not rejected.** They remain
the route for any distribution that needs public trust. Re-opening them is an
owner decision with a procurement step; R10.3's researched routes and costs are
the starting evidence, to be re-verified against the vendors' primary sources.

**D3 — EV is not recommended.** It does not remove the SmartScreen reputation
cost that once justified it, and it is the most expensive public route.

**D4 — Store/MSIX is deferred and is not this product's route.** The Store is
the only Microsoft re-signing route, it applies to MSIX/AppX, and this product
is an XLL delivered in an MSI. Revisit **only** if "Microsoft-signed" becomes a
hard customer requirement; that would be a new packaging decision (MSIX, not
MSI), not a signing swap.

**D5 — The public Trust Center gate stays open until a public route is used.**
L22 and the R10.3 public-certificate release blocker are unchanged. No Phase 12
document claims a public Trust Center pass, and a self-signed artifact is never
described as publicly trusted.

**D6 — No certificate secret enters the repository.** Signing is opt-in via an
environment-injected certificate; the build works unsigned and clearly labels
the result. The private key and any timestamp-authority credential live outside
the repository and outside the MSI.

## Consequences

- The customer's IT must deploy the certificate before the signed XLL loads
  without an untrusted-publisher experience. R12.3 records the observed states
  before and after trust deployment.
- Any future public distribution needs a second signing decision and a procured
  certificate; the work is not lost, because the signing hook and verification
  are route-independent.
- Microsoft cannot sign this MSI on request, and no document here may imply
  otherwise.
- EV's rejection is recorded so a future reader does not re-litigate it from
  memory.
- The MSI and XLL both carry a publisher identity from the same certificate,
  so the customer verifies one thumbprint, not two.

## Alternatives considered

- **Public OV certificate in v1.** Deferred: procurement lead time, cost, and
  the hardware-token/HSM requirement, none of which the one-company sale needs
  when the customer can deploy trust itself.
- **Artifact Signing in v1.** Deferred: eligibility depends on the vendor's
  legal entity and Microsoft's published rules, and it is an online managed
  service the build would depend on. It is the preferred public route when one
  is needed.
- **EV certificate.** Rejected as a recommendation: higher cost, mandatory
  hardware, and no SmartScreen bypass since 2024.
- **Store/MSIX.** Rejected for v1: it is a packaging change, not a signing
  change, and the Store does not sign MSIs.
- **Unsigned MSI with a hash only.** Rejected: no publisher identity, and the
  customer's trust policy has nothing to anchor on.
