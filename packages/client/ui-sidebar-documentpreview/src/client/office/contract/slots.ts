/**
 * The office preview's child seats and their copy namespace.
 *
 * Two seats, each with a different reason to exist:
 * - `sidebar.right.tab.document.office.pdf` is the PDF presentation the office
 *   body mounts from Office-owned converted bytes, dispatched with the standard
 *   tab-information hook so the entry can read the tab it renders inside.
 * - `sidebar.right.tab.document.office.notice` is the cross-plugin notice about
 *   the legacy source this copy was made from. The plugin that performed the
 *   conversion owns the record, so it contributes the notice through this seat
 *   and the office body owes it nothing but the address it displays.
 *
 * TYPE HOME RATIONALE: the office registration in `../index.ts` declares these
 * slots at runtime, and any plugin registering into one already depends on the
 * document-preview package for the declaration. The types therefore live with
 * their declarer, and the package's client entry re-exports them so a consumer
 * program that never touches this folder still merges the rows.
 */
import type { SlotHookFactory } from '@forwork/client-ui-slots'
import type { UseSidebarRightTabInfo } from '@forwork/client-ui-sidebar-right/client'
import type { DocumentBodyOwner } from '../../document/contract.ts'

/** What the office body hands a converted-source notice. */
export interface OfficeNoticeOwner {
  /** Address of the converted resource this body displays. */
  readonly resourceAddress: string
}

declare module '@forwork/client-ui-slots' {
  interface SlotMap {
    /** PDF presentation supplied with Office-owned converted bytes. */
    'sidebar.right.tab.document.office.pdf': {
      kind: 'keyed'
      scope: 'session'
      owner: DocumentBodyOwner
      hookContext: UseSidebarRightTabInfo
      inject: { hooks: { tabInfo: SlotHookFactory<'sidebar.right.tab.document', UseSidebarRightTabInfo> } }
    }
    /**
     * Cross-plugin notices about the converted source this copy was made from,
     * supplied by the plugin that performed the conversion.
     */
    'sidebar.right.tab.document.office.notice': {
      kind: 'list'
      scope: 'session'
      owner: OfficeNoticeOwner
    }
  }
}
