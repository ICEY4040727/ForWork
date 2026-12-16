/**
 * Drop converted-copy notices once their preview tab is gone.
 *
 * The office tab's close handler forgets its notice itself, but a converted
 * copy can also be shown by the document-preview tab type, which has no close
 * handler of its own. The Sidebar's open-tab inventory is the one place that
 * sees every tab leave, so the plugin diffs it: addresses that were open in the
 * previous snapshot and are open in none now have no surface left to read their
 * record. Nothing is forgotten on the first snapshot — a record is written
 * before its tab opens, and forgetting there would race the open.
 */
import type { HostObservable } from '@forwork/client-ui-slots'
import type { SidebarRightOpenTab } from '@forwork/client-ui-sidebar-right/client'
import type { OfficeLegacyNotices } from './notices.ts'

/** What the prune pass watches and writes. */
export interface PruneLegacyNoticesDeps {
  /** The Sidebar's open-tab inventory across adopted Sessions. */
  readonly openTabs: HostObservable<readonly SidebarRightOpenTab[]>
  /** The plugin-owned converted-copy notices. */
  readonly notices: OfficeLegacyNotices
}

/**
 * Forget records whose converted tab left the inventory.
 * @param deps - the open-tab inventory and the notice store.
 * @returns stops pruning.
 */
export function pruneLegacyNotices(deps: PruneLegacyNoticesDeps): () => void {
  const { openTabs, notices } = deps
  let open = new Set<string>()
  let seeded = false
  const prune = (): void => {
    const current = new Set(openTabs.getSnapshot().map(tab => tab.contentId))
    if (seeded) {
      for (const address of open) {
        if (!current.has(address)) notices.forget(address)
      }
    }
    seeded = true
    open = current
  }
  prune()
  return openTabs.subscribe(prune)
}
