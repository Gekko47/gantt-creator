# ADR-0085 — Licensing is contractual, perpetual per major version, and not enforced in the product

- **Status**: Accepted (owner decisions 2026-12-09; implementation **planned**, not started)
- **Date**: 2026-12-09
- **Work item**: R12.4 (`docs/work-items/R12.4-contractual-licence-record.md`)
- **Phase**: 12, the post-R11.4 commercial track. Adds no product enforcement, no dependency, and no network call.

## Context

The one-company sale needs a licence that the customer's procurement can accept,
without turning the add-in into a licensed product with activation, keys or an
online check. The owner's direction is that **speed dominates**: the commercial
relationship is the control, not the binary.

Three constraints shape the decision:

- `AGENTS.md` requires **offline operation** with no telemetry, cloud API,
  online licence check or hidden network fallback. Any activation or
  verification service would reverse that invariant.
- The product is a desktop Excel add-in distributed as a signed MSI after
  R11.4. A technical licence check would add a failure mode that can lock a
  paying customer out of their own workbook, which is a worse commercial
  outcome than the risk it mitigates.
- The sale is to **one company**, so the licence population is known and the
  commercial record is sufficient.

## Decision

**D1 — The licence is a commercial document, not a technical control.** A
perpetual licence is issued for the **purchased major version**. Updates within
that major version are free. A later major version requires a new licence
record; it is not silently covered by the earlier one.

**D2 — No in-product licence enforcement.** The product contains no ECDSA or
other signature verification, no licence key, no activation code, no seat
counter, no hardware binding, no expiry check, no feature gate, no start-up
gate, and no licence server. No licence generator or key-custody tooling is
built. A licence key that does not exist cannot leak, be revoked, or fail open.

**D3 — An optional licence record file lives in `%ProgramData%`, machine-wide,
and is never an MSI component.** If the customer wants a machine-readable
record, it is delivered by the vendor/IT to `%ProgramData%`, outside the MSI.
The installer does not create it, own it, upgrade it or remove it, so it
survives install, upgrade and uninstall. Its exact path, name and schema are
fixed at implementation (R12.4) and recorded there; this ADR does not invent
them.

**D4 — Absence of a record is a supported state.** A machine without the record
runs the full product with no warning, no nag, no expiry and no degraded
behaviour. The record is **not** a licence check and never becomes one.

**D5 — When a record is present, About/Diagnostics may display the licensee and
the purchased major version.** The read is on demand, informational only, and
silent on absent or malformed input. It starts no watcher, timer or background
task, and makes no network call.

**D6 — Vendor issuance is a manual commercial process.** The R12.4 template is
completed from the commercial agreement, the licence reference is recorded, the
record file is delivered if wanted, and the commercial copy is retained. No
online service, no signing service and no key custody is involved.

**D7 — The product stays offline.** No telemetry, no usage reporting, no
"phone home", no remote kill switch. This ADR adds nothing that could be
mistaken for one.

## Consequences

- The customer can deploy and run the product without a licence file, an
  internet connection or an activation step. That is the intended commercial
  trade: the contract governs use, and the product does not police it.
- There is **no technical deterrent** against unlicensed use. The recorded
  mitigation is commercial and legal, not technical (see
  `docs/KNOWN-LIMITATIONS.md`, L29).
- A future request for enforcement is a **new decision**, not an extension of
  this ADR. It would need an ADR amendment, an owner decision, and a
  re-examination of the offline invariant.
- The licence record file is a deployment artifact the customer's IT manages.
  Because it is not an MSI component, its lifecycle is theirs, and the product
  must tolerate its absence indefinitely.
- Renewals, transfers, seat counts and support terms are commercial-document
  matters; this ADR deliberately does not encode them.

## Alternatives considered

- **ECDSA-signed licence with in-product verification.** Rejected: it builds a
  key generator and custody process, adds a check that can fail a paying
  customer, and buys a deterrent the one-company sale does not need (D-12.3).
- **Online activation or a licence service.** Rejected: it violates the offline
  invariant and creates an availability dependency for a desktop tool.
- **Machine-binding fingerprint.** Rejected: it is enforcement by another name,
  it breaks on hardware refresh, and it collects machine data the product
  otherwise never touches.
- **An MSI-installed record file.** Rejected: an MSI component is removed or
  replaced by the installer, which would delete a customer's licence record on
  uninstall or upgrade (D-12.5).
- **A licence nag screen.** Rejected: absence is a supported state, and a nag
  is enforcement with worse manners.
