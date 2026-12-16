/**
 * Converted-copy records live exactly as long as a tab can display them.
 *
 * The office tab's close handler forgets its own record, but a converted copy
 * shown by the document-preview tab type has no close handler; the open-tab
 * inventory is the one place every tab leaves from. The diff seeds on the
 * first snapshot (a record is written before its tab opens) and then forgets
 * only addresses that were open before and are open nowhere now.
 */
import { describe, expect, it } from 'vitest'
import { brandString } from '@forwork/brand'
import type { SessionId } from '@forwork/session/types'
import type { TabId } from '@forwork/client-ui-dockkit'
import { createSnapshotStore } from '@forwork/client-store'
import type { SidebarRightOpenTab } from '@forwork/client-ui-sidebar-right/client'
import { createOfficeLegacyNotices } from '../src/client/notices.ts'
import { pruneLegacyNotices } from '../src/client/notice-lifecycle.ts'

const SESSION = brandString<SessionId>('s-1')
const OPEN = 'dsh-resource://file/session/s-1/.dsh/office-tmp/convert-abc/report.docx'
const NEVER_OPEN = 'dsh-resource://file/session/s-1/.dsh/office-tmp/convert-def/report.docx'
const LATER = 'dsh-resource://file/session/s-1/.dsh/office-tmp/convert-ghi/report.docx'

function tab(contentId: string, tabId = 'tab-1'): SidebarRightOpenTab {
  return { sessionId: SESSION, tabId: brandString<TabId>(tabId), kind: 'office', contentId }
}

describe('pruneLegacyNotices', () => {
  it('forgets nothing on the first snapshot, even for a record whose tab is not open', () => {
    const notices = createOfficeLegacyNotices()
    const openTabs = createSnapshotStore<readonly SidebarRightOpenTab[]>([tab(OPEN)])
    notices.remember(OPEN, 'work/open.doc')
    notices.remember(NEVER_OPEN, 'work/never.doc')
    const stop = pruneLegacyNotices({ openTabs, notices })
    expect(notices.source.getSnapshot()).toEqual({
      [OPEN]: { source: 'work/open.doc', dismissed: false },
      [NEVER_OPEN]: { source: 'work/never.doc', dismissed: false },
    })
    stop()
  })

  it('keeps a record while its address stays open and forgets it once the tab leaves', () => {
    const notices = createOfficeLegacyNotices()
    const openTabs = createSnapshotStore<readonly SidebarRightOpenTab[]>([tab(OPEN)])
    notices.remember(OPEN, 'work/open.doc')
    notices.remember(NEVER_OPEN, 'work/never.doc')
    const stop = pruneLegacyNotices({ openTabs, notices })

    openTabs.set([tab(OPEN), tab(LATER, 'tab-2')])
    expect(notices.source.getSnapshot()[OPEN]).toEqual({ source: 'work/open.doc', dismissed: false })
    expect(notices.source.getSnapshot()[NEVER_OPEN]).toEqual({ source: 'work/never.doc', dismissed: false })

    openTabs.set([tab(LATER, 'tab-2')])
    expect(notices.source.getSnapshot()[OPEN]).toBeUndefined()
    // A record written before its own tab opened still survives one snapshot that never held it.
    expect(notices.source.getSnapshot()[NEVER_OPEN]).toEqual({ source: 'work/never.doc', dismissed: false })
    stop()
  })

  it('stops pruning once its subscription is disposed', () => {
    const notices = createOfficeLegacyNotices()
    const openTabs = createSnapshotStore<readonly SidebarRightOpenTab[]>([tab(OPEN)])
    notices.remember(OPEN, 'work/open.doc')
    const stop = pruneLegacyNotices({ openTabs, notices })
    stop()
    openTabs.set([])
    expect(notices.source.getSnapshot()[OPEN]).toEqual({ source: 'work/open.doc', dismissed: false })
  })
})
