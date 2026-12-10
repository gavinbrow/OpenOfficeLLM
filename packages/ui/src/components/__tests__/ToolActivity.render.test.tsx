// The step rows live inside a collapsed group, so the only way to see what a
// tool returned is to open it. An image comes back as a ref rather than as
// result text, so the row has to say it is there.

import { describe, it, expect } from 'vitest'
import { render, screen } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import type { AttachmentRef, ChatMessage } from '@openofficellm/shared'
import { ToolActivity, buildTranscript } from '../ToolActivity'

const OPTS = { showReasoning: true }

function images(...fileNames: string[]): AttachmentRef[] {
  return fileNames.map((fileName) => ({
    id: fileName,
    fileName,
    kind: 'image',
    mimeType: 'image/png',
    tokenEstimate: 0,
  }))
}

/** A call and its result, folded into the activity group that renders them. */
function groupFor(messages: ChatMessage[]) {
  const rows = buildTranscript(messages, OPTS)
  const row = rows.find((r) => r.kind === 'activity')
  if (!row || row.kind !== 'activity') throw new Error('no activity group was built')
  return row.group
}

const call: ChatMessage = {
  id: 'a1',
  role: 'assistant',
  content: '',
  toolCalls: [{ id: 'c1', name: 'read_image', arguments: '{"slide":1}' }],
}

function result(attachments?: AttachmentRef[]): ChatMessage {
  return {
    id: 't1',
    role: 'tool',
    content: 'Slide 1',
    toolCallId: 'c1',
    toolName: 'read_image',
    ...(attachments ? { attachments } : {}),
  }
}

async function openGroup(messages: ChatMessage[]) {
  const user = userEvent.setup()
  render(<ToolActivity group={groupFor(messages)} />)
  await user.click(screen.getByRole('button', { name: /1 step/ }))
}

describe('ToolActivity step rows', () => {
  it('labels a result that attached an image', async () => {
    await openGroup([call, result(images('slide-1.png'))])

    expect(screen.getByText('1 image attached')).toBeInTheDocument()
    expect(screen.queryByText('running…')).not.toBeInTheDocument()
  })

  it('says how many images there are when there are several', async () => {
    await openGroup([call, result(images('a.png', 'b.png'))])

    expect(screen.getByText('2 images attached')).toBeInTheDocument()
  })

  it('adds no label to a result without images', async () => {
    await openGroup([call, result()])

    expect(screen.queryByText(/image attached/)).not.toBeInTheDocument()
  })

  it('shows the running indicator until the result arrives', async () => {
    await openGroup([call])

    expect(screen.getByText('running…')).toBeInTheDocument()
    expect(screen.queryByText(/image attached/)).not.toBeInTheDocument()
  })
})
