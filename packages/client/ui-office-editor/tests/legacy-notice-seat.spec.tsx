// @vitest-environment jsdom
/**
 * The converted-copy notice's preview seat.
 *
 * The seat is contributed to the document-preview body, so it reads the same
 * plugin-owned records as the office tab that performed the conversion: a
 * record names its legacy source, dismissal is one shared write, and a record
 * dismissed from the preview body stays hidden in the office tab.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render } from '@testing-library/react'
import type { RemoteResult } from '@forwork/typert-protocol'
import type { OfficeDocumentReadResult, OfficeDocumentSaveResult, OfficeDocumentSnapshot } from '@forwork/office-exchange/types'
import { sessionFileAddress } from '@forwork/util-workspace-path'
import { legacyNoticeSeatInjected } from '../src/client/face.ts'
import { LegacyNotice } from '../src/client/LegacyNotice.tsx'
import type { LegacyNoticeProps } from '../src/client/LegacyNotice.tsx'
import { createOfficeLegacyNotices } from '../src/client/notices.ts'
import { OfficePanel } from '../src/client/OfficePanel.tsx'
import { en } from '../src/client/locales.ts'
import type { OfficeDocumentRemote } from '../src/client/useOfficeDocument.ts'
import { bindObservable } from './observable.ts'
import { panelFixture, translate } from './panel.tsx'

afterEach(cleanup)

const ADDRESS = sessionFileAddress('s-1', '.dsh/office-tmp/convert-abc/report.docx')
const SOURCE = 'work/report.doc'
const SNAPSHOT: OfficeDocumentSnapshot = { kind: 'workbook', data: { id: 'book' } }

function noticeText(): string {
  return en.legacyNotice.replace('{source}', SOURCE)
}

function editableRemote(): OfficeDocumentRemote {
  return {
    read: async (): Promise<RemoteResult<OfficeDocumentReadResult>> => ({
      ok: true,
      value: { format: 'docx', snapshot: SNAPSHOT, unsupported: [], version: 'v1' },
    }),
    convertLegacy: vi.fn(),
    save: async (): Promise<RemoteResult<OfficeDocumentSaveResult>> => ({ ok: true, value: { version: 'v2' } }),
    writeDraft: vi.fn(),
    readDraft: async () => ({ ok: true, value: null }),
    clearDraft: async () => ({ ok: true, value: undefined }),
  }
}

/** The seat's composed props, wired to the same plugin face the registration builds. */
function seatProps(notices: ReturnType<typeof createOfficeLegacyNotices>): LegacyNoticeProps {
  const face = legacyNoticeSeatInjected(notices)
  return {
    resourceAddress: ADDRESS,
    useLegacyNotice: bindObservable(face.hooks.legacyNotice),
    dismissLegacyNotice: face.dismissLegacyNotice,
    t: translate,
  } as LegacyNoticeProps
}

describe('LegacyNotice', () => {
  it('renders nothing while the shared store has no record for its address', () => {
    const notices = createOfficeLegacyNotices()
    const view = render(<LegacyNotice {...seatProps(notices)} />)
    expect(view.container.innerHTML).toBe('')
  })

  it('names the legacy source the converted copy came from', () => {
    const notices = createOfficeLegacyNotices()
    const view = render(<LegacyNotice {...seatProps(notices)} />)
    act(() => { notices.remember(ADDRESS, SOURCE) })
    expect(view.getByText(noticeText())).toBeDefined()
    expect(view.container.querySelector('[data-office-legacy-notice]')).not.toBeNull()
    expect(view.getByText(en.dismiss)).toBeDefined()
  })

  it('writes the dismissal into the shared store and removes the banner', () => {
    const notices = createOfficeLegacyNotices()
    const view = render(<LegacyNotice {...seatProps(notices)} />)
    act(() => { notices.remember(ADDRESS, SOURCE) })
    fireEvent.click(view.getByText(en.dismiss))
    expect(notices.source.getSnapshot()[ADDRESS]).toEqual({ source: SOURCE, dismissed: true })
    expect(view.queryByText(noticeText())).toBeNull()
  })

  it('shares one dismissal between the preview seat and the office tab', () => {
    const notices = createOfficeLegacyNotices()
    act(() => { notices.remember(ADDRESS, SOURCE) })
    const seat = render(<LegacyNotice {...seatProps(notices)} />)
    fireEvent.click(seat.getByText(en.dismiss))
    expect(notices.source.getSnapshot()[ADDRESS]?.dismissed).toBe(true)
    seat.unmount()

    const fixture = panelFixture({ address: ADDRESS, remote: editableRemote() })
    const face = legacyNoticeSeatInjected(notices)
    const panel = render(<OfficePanel
      {...fixture.props}
      useLegacyNotice={bindObservable(face.hooks.legacyNotice)}
      dismissLegacyNotice={face.dismissLegacyNotice}
    />)
    expect(panel.queryByText(noticeText())).toBeNull()
    // The same binding shows a live record, so the hidden banner above is the dismissal's effect.
    act(() => { notices.remember(ADDRESS, SOURCE) })
    expect(panel.getByText(noticeText())).toBeDefined()
    fireEvent.click(panel.getByText(en.dismiss))
    expect(notices.source.getSnapshot()[ADDRESS]).toEqual({ source: SOURCE, dismissed: true })
    expect(panel.queryByText(noticeText())).toBeNull()
  })
})
