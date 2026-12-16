export function usesIsolatedModelLayout(): boolean {
  try {
    return window.sessionStorage.getItem('foraoffice.docs.modelViewport') !== '1'
  } catch {
    return true
  }
}

export function openModelLayoutPort(): MessagePort {
  const { port1, port2 } = new MessageChannel()
  window.postMessage(
    {
      type: 'docs:connect-layout',
      width: window.innerWidth,
      height: window.innerHeight,
      expectedScale: window.devicePixelRatio,
    },
    '*',
    [port2],
  )
  return port1
}

/** A pending open owns the connection until the document viewport takes it. */
export function reserveModelLayoutPort() {
  let port: MessagePort | undefined = openModelLayoutPort()
  return {
    take() {
      const ready = port
      port = undefined
      return ready
    },
    destroy() {
      port?.close()
      port = undefined
    },
  }
}

export type ModelLayoutReservation = ReturnType<typeof reserveModelLayoutPort>
