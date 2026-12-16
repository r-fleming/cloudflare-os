# Workspace ownership handoff

Implemented: an owner-only, read-only dependency review in Share for the whole workspace. It lists connections even if no gadget currently binds them, and hooks even if disabled. It is a point-in-time inventory, not a readiness guarantee or a transfer. No repository, backup or blueprint is required.

## Review stack and authorization boundary

1. Inventory (owner only). No mutation or invitation.
2. Eligibility (SharingManager.handoffGrant). Use current effective build access **and** a direct owner-to-user workspace grant. A link, a gadget grant, an indirect invitation or a directory entry is insufficient. The owner must use the existing Share flow first. No privileged invite path, including for admins.
3. Request. Store one expiring nomination for seven days. Bind it to the current owner, recipient and grant creation time. Either party can withdraw. The recipient opens this workspace in the usual way and confirms readiness. Re-run authorizeCollaborator with requireBuild, including the existing workspace observer checks, and re-read the live request after the await. The request contains no credentials. A timestamp is not a durable grant generation: **never** use this planning record as transfer authorization.
4. Workspace Share UI. Both parties check the request manually. No notifications or automatic transfer. Owner can only select a direct builder; the backend is authoritative.
5. Regression tests and the release criteria below. These layers stop at readiness, by design.

### Required next layers (not shipped)

6. **Keep resource checks after promotion.** Today open() exempts the owner, while a builder passes through authorizeCollaborator and ensureObserver. Promoting first and deleting old connections would therefore be unsafe, including for data already in history. Before any transfer, retain verifiers for all existing protected observations independent of execution connections. Require the incoming identity to pass the same full-workspace observer checks on every open and scope change, even as owner. Retain restricted-data and owner-only-invite policies. If the former account is gone and a resource cannot be verified, refuse promotion; do not clear the ledger. A recovery admin may not waive verification. Test a loss of source permissions both before and after acceptance.
7. **Quiesce and disconnect.** Add a persistent execution barrier covering agent turns, hooks, schedules, queued actions, stored callbacks, and live sessions. Require every provider to support safe retirement or refuse the handoff. Verifying access to historical content is not permission to run new actions. Never inherit owner-scoped admin access, approvals or account defaults. Test an old callback after restart and a connection shared by two workspaces.
8. **Commit and recover.** Require fresh explicit consent against a versioned snapshot. Recheck normal share policy and observer authorization with the workspace frozen. Atomically update owner, sharing graph and generation. The sharing manager currently assumes a stable owner; discard it and old sessions. Recompute collaborator and link reachability, retaining no greater access than before; require review of affected people. Reconcile listings and directory via retryable jobs. Enable the ownership action only after interruption and revocation tests pass.
9. **Reconnect and resume.** Recreate bindings with the new owner's approved accounts. Have the recipient separately approve each automation before it resumes. Recovery for a departed owner is a distinct audited entry point to the same checks, not a shortcut.

## Proposed transfer protocol

Keep the Overseer and gadget IDs, URLs, code, history and stored business data in place. This includes every chat and file, not just shared gadgets. Show that scope before consent. Enforce restricted-data policy and retention constraints. Do not automatically keep the former owner as an editor.

1. The owner nominates an eligible same-tenant user. If the owner has already left, require a distinct audited recovery permission and reason; an admin content grant or collaboration alone is insufficient. Notify both parties. Keep the offer expiring, cancelable and bound to a specific owner, recipient and workspace revision. Acceptance by the recipient is mandatory.
2. Have the recipient stage their own connections by role without exposing them to running code. Include account defaults, model billing, nested agent bindings and scheduled tasks. Never copy credentials or authorize old code against a new account without review. Changes to access, code or dependencies invalidate consent.
3. Persist a transfer ID and freeze writes, background jobs, hook delivery, active sessions and pending approvals. Drain in-flight operations. Require a workspace-scoped way to invalidate old connection authority, including persisted callbacks, without revoking accounts elsewhere. Block unsupported resources rather than assuming rebinding is enough. Preserve disconnected slots by name.
4. Commit ownership and an authority generation in the Overseer. Reject stale generations on every entry point. Reconcile both user listings, directory, notifications, sharing links, observer requirements and admin grants idempotently. Record actor, time, outcome and outstanding dependencies without secrets. Keep the workspace paused on uncertain cleanup; never fall back to the old identity.
5. Show the successor a reconnect checklist. Verify access and destinations, explicitly approve replacement hooks and resume once. Surface missed events instead of replaying writes. Notify both parties when complete.

## Release gates

Test owner departure before acceptance, unauthorized and cross-tenant recovery, cancellation, stale offers, concurrent deletion and acceptance, and restricted data. Interrupt each phase and retry. Verify existing links and application state survive, old sessions and scheduled callbacks cannot act, unrelated workspaces still function, and each automation fires at most once. Include a workspace with no connections and one with missing resources.
