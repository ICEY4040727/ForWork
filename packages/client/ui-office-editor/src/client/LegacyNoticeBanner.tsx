/**
 * The converted-copy notice: names the legacy source and offers its dismissal.
 *
 * Shared by the office tab's body and the preview tab's notice seat, so the two
 * surfaces say the same thing in the same markup; each host owns the visibility
 * rule and the store the dismissal reaches.
 */
import type { ReactNode } from 'react'
import type { PropsLocale } from '@forwork/client-ui-slots'
import css from './OfficePanel.module.css'

/**
 * Name the legacy source a converted copy came from.
 * @param props - the source path, the dismiss action, and this namespace's copy.
 * @returns the banner.
 */
export function LegacyNoticeBanner(props: {
  readonly source: string
  readonly onDismiss: () => void
  readonly t: PropsLocale<'officeEditor'>['t']
}): ReactNode {
  return <p className={css.banner} data-office-legacy-notice>
    <span>{props.t('legacyNotice', { source: props.source })}</span>
    <button type="button" className={css.bannerAction} data-office-dismiss-legacy onClick={props.onDismiss}>
      {props.t('dismiss')}
    </button>
  </p>
}
