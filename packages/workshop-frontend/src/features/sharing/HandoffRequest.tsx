import { useState } from 'react'
import type { RpcStub } from 'capnweb'
import type { CollaboratorInfo, Overseer } from '@gadgets/workshop-shared/api'
import { WorkshopButton } from '../../components/WorkshopControls'

type Request = Awaited<ReturnType<Overseer['getHandoffRequest']>>

type Props = {
  overseer: RpcStub<Overseer>
  collaborators: CollaboratorInfo[]
  ownerId: string | undefined
}

export function HandoffRequest({ overseer, collaborators, ownerId }: Props) {
  const [request, setRequest] = useState<Request | undefined>(undefined)
  const [busy, setBusy] = useState(false)
  const [failed, setFailed] = useState(false)
  const eligible = collaborators.filter(c => c.access.role === 'build' && c.addedBy.some(edge =>
    edge.type === 'user' && edge.sharer === ownerId && (edge.role ?? 'build') === 'build'))

  async function refresh(change?: () => Promise<void>) {
    setBusy(true)
    setFailed(false)
    try {
      await change?.()
      setRequest(await overseer.getHandoffRequest())
    } catch {
      setFailed(true)
      setRequest(undefined)
    } finally {
      setBusy(false)
    }
  }

  return (
    <details className="mt-3 rounded-xl border border-kumo-line p-3 text-sm">
      <summary className="cursor-pointer font-medium">Workspace handoff request</summary>
      <div className="mt-3 space-y-3 break-words text-kumo-subtle">
        <p>This records readiness only. It does not transfer ownership, grant access or change connections.</p>
        <WorkshopButton size="sm" tone="secondary" disabled={busy} onClick={() => refresh()}>
          {busy ? 'Checking…' : 'Check request'}
        </WorkshopButton>
        {failed && <p role="alert">Could not confirm the request. Reopen the workspace to verify access and check again.</p>}
        {request === null && (ownerId ? <>
          <p>Only people you directly invited to the whole workspace qualify. Ask the recipient to open Share and check this request within seven days.</p>
          {eligible.map(({ profile }) => (
            <div key={profile.id} className="flex flex-wrap items-center justify-between gap-2">
              <span>{profile.name} ({profile.id})</span>
              <WorkshopButton size="sm" tone="secondary" disabled={busy}
                onClick={() => refresh(() => overseer.requestHandoff(profile.id))}>Request handoff</WorkshopButton>
            </div>
          ))}
        </> : <p>No active request for you.</p>)}
        {request && <>
          <p role="status">{request.recipient} · {request.acknowledged ? 'Readiness confirmed' : 'Awaiting confirmation'} · Expires {new Date(request.expires).toLocaleString()}</p>
          <div className="flex flex-wrap gap-2">
            {!ownerId && !request.acknowledged && (
              <WorkshopButton size="sm" tone="primary" disabled={busy}
                onClick={() => refresh(() => overseer.respondToHandoff(request.id, 'acknowledge'))}>Confirm readiness</WorkshopButton>
            )}
            <WorkshopButton size="sm" tone="secondary" disabled={busy}
              onClick={() => refresh(() => overseer.respondToHandoff(request.id, 'withdraw'))}>Withdraw request</WorkshopButton>
          </div>
        </>}
      </div>
    </details>
  )
}
