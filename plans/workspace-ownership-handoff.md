# Workspace ownership handoff

Implemented: an owner-only, read-only dependency review in Share for the whole workspace. It lists connections even if no gadget currently binds them, and hooks even if disabled. It is a point-in-time inventory, not a readiness guarantee or a transfer. No repository, backup or blueprint is required.

## Proposed transfer protocol

Keep the Overseer and gadget IDs, URLs, code, history and stored business data in place. This includes every chat and file, not just shared gadgets. Show that scope before consent. Enforce restricted-data policy and retention constraints. Do not automatically keep the former owner as an editor.

1. The owner nominates an eligible same-tenant user. If the owner has already left, require a distinct audited recovery permission and reason; an admin content grant or collaboration alone is insufficient. Notify both parties. Keep the offer expiring, cancelable and bound to a specific owner, recipient and workspace revision. Acceptance by the recipient is mandatory.
2. Have the recipient stage their own connections by role without exposing them to running code. Include account defaults, model billing, nested agent bindings and scheduled tasks. Never copy credentials or authorize old code against a new account without review. Changes to access, code or dependencies invalidate consent.
3. Persist a transfer ID and freeze writes, background jobs, hook delivery, active sessions and pending approvals. Drain in-flight operations. Require a workspace-scoped way to invalidate old connection authority, including persisted callbacks, without revoking accounts elsewhere. Block unsupported resources rather than assuming rebinding is enough. Preserve disconnected slots by name.
4. Commit ownership and an authority generation in the Overseer. Reject stale generations on every entry point. Reconcile both user listings, directory, notifications, sharing links, observer requirements and admin grants idempotently. Record actor, time, outcome and outstanding dependencies without secrets. Keep the workspace paused on uncertain cleanup; never fall back to the old identity.
5. Show the successor a reconnect checklist. Verify access and destinations, explicitly approve replacement hooks and resume once. Surface missed events instead of replaying writes. Notify both parties when complete.

## Release gates

Test owner departure before acceptance, unauthorized and cross-tenant recovery, cancellation, stale offers, concurrent deletion and acceptance, and restricted data. Interrupt each phase and retry. Verify existing links and application state survive, old sessions and scheduled callbacks cannot act, unrelated workspaces still function, and each automation fires at most once. Include a workspace with no connections and one with missing resources.
