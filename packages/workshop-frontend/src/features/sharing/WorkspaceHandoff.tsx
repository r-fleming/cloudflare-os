import { useState } from 'react'
import type { RpcStub } from 'capnweb'
import type { Overseer } from '@gadgets/workshop-shared/api'
import { WorkshopButton } from '../../components/WorkshopControls'

type Preview = Awaited<ReturnType<Overseer['previewWorkspaceHandoff']>>

export function WorkspaceHandoff({ overseer, restricted }: {
  overseer: RpcStub<Overseer>
  restricted: boolean
}) {
  const [review, setReview] = useState<Preview | 'loading' | 'failed' | null>(null)

  async function refresh() {
    setReview('loading')
    try {
      setReview(await overseer.previewWorkspaceHandoff())
    } catch {
      setReview('failed')
    }
  }

  return (
    <details className="mt-3 rounded-xl border border-kumo-line p-3 text-sm">
      <summary className="cursor-pointer font-medium">Plan a workspace handoff</summary>
      <div className="mt-3 space-y-3 text-kumo-subtle">
        <p>Sharing does not transfer ownership. This review covers the whole workspace and changes nothing. Check chats, files, stored data, pending actions and existing shares before choosing a successor.</p>
        {restricted && <p className="text-kumo-danger">This workspace contains restricted data. Review access restrictions before proceeding.</p>}
        <WorkshopButton tone="secondary" size="sm" disabled={review === 'loading'} onClick={refresh}>
          {review === 'loading' ? 'Checking…' : review ? 'Refresh review' : 'Review dependencies'}
        </WorkshopButton>
        {review === 'failed' && <p role="alert">Could not load the workspace inventory. Try again.</p>}
        {review && typeof review === 'object' && (
          <div className="space-y-3 break-words">
            <p role="status">Gadgets: {review.gadgetCount} · Connections: {review.connections.length} · Automations: {review.hooks.length}</p>
            {review.connections.length > 0 && <>
              <p>Verify access under the successor’s own accounts. Never share credentials.</p>
              <ul className="list-inside list-disc">
                {review.connections.map(c => <li key={c.id}>{c.title} — {c.kind === 'admin' ? 'Recheck deployment admin eligibility' : c.kind === 'ambient' ? 'Check account defaults' : c.kind === 'agentSpawner' ? 'Review agent dependencies' : c.kind === 'aiModel' ? 'Review model access' : 'Review connection'}</li>)}
              </ul>
            </>}
            {review.hooks.length > 0 && <>
              <p>Replacing a connection does not move its hooks. Plan when to pause and verify each automation.</p>
              <ul className="list-inside list-disc">
                {review.hooks.map(h => <li key={h.id}>{h.description.title} — {h.enabled ? 'Enabled' : 'Disabled'} ({review.connections.find(c => c.id === h.gatekeeperId)?.title ?? 'Connection missing'})</li>)}
              </ul>
            </>}
          </div>
        )}
      </div>
    </details>
  )
}
