// 极简事件总线：on 返回取消订阅函数，destroy 时统一清空。
export function createEmitter() {
  const map = new Map()

  function on(name, fn) {
    if (typeof fn !== 'function') return () => {}
    const list = map.get(name) || []
    list.push(fn)
    map.set(name, list)
    return () => off(name, fn)
  }

  function off(name, fn) {
    const list = map.get(name)
    if (!list) return
    map.set(name, list.filter((f) => f !== fn))
  }

  function emit(name, payload) {
    const list = map.get(name)
    if (!list || !list.length) return
    for (const fn of [...list]) {
      try {
        fn(payload)
      } catch (err) {
        // 单个监听器异常不应中断其余监听器
        if (typeof console !== 'undefined') console.error(`[kwebdoc] listener error on "${name}"`, err)
      }
    }
  }

  function clear() {
    map.clear()
  }

  return { on, off, emit, clear }
}
