/**
 * The preview body's converted-source notice, contributed by the plugin that
 * performed the conversion.
 *
 * The preview package owns only the slot and the body's address; this plugin
 * owns the notice record, so the banner reaches the other tab type without
 * either package importing the other's runtime values.
 */
import type { ReactNode } from 'react'
import type { InjectFace, PropsLocale, PropsRuntime } from '@forwork/client-ui-slots'
import type {} from '@forwork/client-ui-sidebar-documentpreview/client'
import type { LegacyNoticeSeatInjected } from './face.ts'
import { LegacyNoticeBanner } from './LegacyNoticeBanner.tsx'

/** The seat's composed props: the body's resource address, the injected store, and this namespace's copy. */
export type LegacyNoticeProps =
  & PropsRuntime<'sidebar.right.tab.document.office.notice'>
  & PropsLocale<'officeEditor'>
  & InjectFace<LegacyNoticeSeatInjected>

/**
 * Show the converted-copy notice for the body's resource until it is dismissed.
 * @param props - the address the body displays, the shared notice store, and copy.
 * @returns the banner, or `null` while no live notice names this address.
 */
export function LegacyNotice({ useLegacyNotice, dismissLegacyNotice, resourceAddress, t }: LegacyNoticeProps): ReactNode {
  const notice = useLegacyNotice(value => value[resourceAddress])
  if (notice === undefined || notice.dismissed) return null
  return <LegacyNoticeBanner
    source={notice.source}
    onDismiss={() => { dismissLegacyNotice(resourceAddress) }}
    t={t}
  />
}
