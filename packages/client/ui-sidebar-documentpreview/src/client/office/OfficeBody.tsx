/** Office presents retained conversion results and font notices around the shared PDF view. */
import { useEffect, type ReactNode } from 'react'
import type { PropsLocale, PropsRenderSlots, PropsStore } from '@forwork/client-ui-slots'
import type { TabId } from '@forwork/client-ui-dockkit'
import { Button, FileTypeIcon, classifyFileType } from '@forwork/client-ui-primitives'
import { pathPartsOf } from '@forwork/util-workspace-path'
import type { DocumentPreviewProps } from '../document/contract.ts'
import { hostFileOf } from '../rpc.ts'
import { LoadingIndicator } from '../LoadingIndicator.tsx'
import type { OfficeLoadInjected } from './face.ts'
import type { OfficeStore } from './store.ts'
import type {} from './contract/slots.ts'
import common from '../TextPreview.module.css'
import css from './OfficeBody.module.css'

/** Office loading callbacks supplied by the registration's services. */
export interface OfficeBodyInjected extends OfficeLoadInjected {
  /** @param tab - owning tab. @param signal - tab lifetime, including hidden bodies. */
  readonly retainTab: (tab: TabId, signal: AbortSignal) => void
}

/** Office body inputs, its private PDF child, and the optional converted-source notice. */
export type OfficeBodyProps = DocumentPreviewProps & PropsStore<OfficeStore> & OfficeBodyInjected
  & PropsLocale<'sidebarOffice'>
  & PropsRenderSlots<'sidebar.right.tab.document.office.pdf' | 'sidebar.right.tab.document.office.notice'>

/**
 * Load one Office revision and preserve its result while its tab remains open.
 * @param props - renderer loading request, tab state, conversion callbacks, and PDF slot.
 * @returns conversion status or the PDF scrollport.
 */
export function OfficeBody(props: OfficeBodyProps): ReactNode {
  const { tab } = props.useTabInfo()
  const { load, retainTab, resourceAddress, t } = props
  const request = props.content.kind === 'renderer' ? props.content : undefined
  const revision = request?.revision
  const held = props.useStore(state => state.byTab[tab.id])
  const view = held?.revision === revision ? held : undefined
  const settled = view?.file !== undefined || view?.failure !== undefined
  useEffect(() => { retainTab(tab.id, tab.signal) }, [retainTab, tab.id, tab.signal])
  // Metadata may replace callbacks without advancing the content revision.
  useEffect(() => {
    if (request === undefined || settled || tab.signal.aborted) return
    const controller = new AbortController()
    const signal = AbortSignal.any([controller.signal, tab.signal])
    load(tab.id, request.revision, hostFileOf(resourceAddress), signal, request.loaded, request.failed)
    return () => { controller.abort() }
  }, [revision, resourceAddress, tab.id, tab.signal, load, settled])
  const file = view?.file
  if (request === undefined) return null
  const notice = props.renderSlot('sidebar.right.tab.document.office.notice', { resourceAddress })
  return <div className={css.body}>
    {notice}
    <div className={css.content}>
      {view?.failure !== undefined
        ? <FailureBody address={resourceAddress} failure={view.failure} onRetry={request.reload} t={t} />
        : file === undefined
          ? <LoadingIndicator label={t('loading')} />
          : props.renderSlot('sidebar.right.tab.document.office.pdf', {
            resourceAddress, content: { kind: 'bytes', data: file.data }, wrap: props.wrap, scrollportRef: props.scrollportRef,
            addResource: props.addResource, setResources: props.setResources,
          }, { entryKey: '@forwork/client-ui-sidebar-documentpreview/office', hookContext: props.useTabInfo })}
    </div>
  </div>
}

/** The office renderer's failure guidance. */
function FailureBody(props: {
  readonly address: string
  readonly failure: { readonly code: string; readonly message: string }
  readonly onRetry: () => void
  readonly t: OfficeBodyProps['t']
}): ReactNode {
  const { name } = pathPartsOf(props.address)
  return <div className={common.empty} data-textpreview-failed={props.failure.code}>
    <FileTypeIcon kind={classifyFileType(name)} size={36} />
    <p className={common.emptyLine}>{props.failure.message}</p>
    <Button size="sm" onClick={props.onRetry}>{props.t('retry')}</Button>
  </div>
}
