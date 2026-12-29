import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { DocViewer, type DocViewerProps } from './react/DocViewer'
import { createViewerController, type ViewerController } from './react/controller'

export type MountOptions = Omit<DocViewerProps, 'styleTarget'>


export interface MountedViewer {
  /** the viewer's state and commands (the one passed in `options.controller`, else its own) */
  controller: ViewerController
  update(next: Partial<MountOptions>): void
  destroy(): void
}

/** Framework-free embedding: renders the viewer into `el`. */
export function mount(el: HTMLElement, options: MountOptions): MountedViewer {
  let root: Root | null = createRoot(el)
  let props = options
  const ownController = createViewerController()
  let controller = options.controller ?? ownController
  const shadow = el.getRootNode() instanceof ShadowRoot ? (el.getRootNode() as ShadowRoot) : undefined
  const render = () => root?.render(createElement(DocViewer, { ...props, controller, styleTarget: shadow }))
  render()
  return {
    get controller() { return controller },
    update(next) {
      props = { ...props, ...next }
      controller = props.controller ?? ownController
      render()
    },
    destroy() {
      root?.unmount()
      root = null
    },
  }
}

