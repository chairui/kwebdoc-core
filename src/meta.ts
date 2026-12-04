// 运行时元信息：构建时由 vite.config.ts 以 package.json 覆盖；
// 直接以 TypeScript 源码运行（smoke 测试 / 本地调试）时走此兜底值。
export interface CoreMeta {
  name: string
  version: string
  license: string
  author: string
  repository: string
}

declare const __KWEBDOC_META__: CoreMeta

const FALLBACK_META: CoreMeta = {
  name: '@kwebdoc/core',
  version: '0.1.0',
  license: 'MIT',
  author: 'chairui <10525379@qq.com>',
  repository: 'https://github.com/kwebdoc/kwebdoc-core',
}

export const CORE_META: CoreMeta = typeof __KWEBDOC_META__ !== 'undefined'
  ? __KWEBDOC_META__
  : FALLBACK_META

let browserBannerShown = false

// 浏览器加载 core 时输出一次程序名、版本、协议与作者信息。
// Node / SSR 环境不输出，避免污染服务端日志与测试。
export function printBrowserBanner() {
  if (browserBannerShown) return
  if (typeof window === 'undefined' || typeof console === 'undefined') return
  browserBannerShown = true
  console.info(
    `%c ${CORE_META.name} %c v${CORE_META.version} %c ${CORE_META.license} %c\nAuthor: ${CORE_META.author}\nRepository: ${CORE_META.repository}`,
    'background:#3178c6;color:#fff;padding:2px 6px;border-radius:3px 0 0 3px;font-weight:bold',
    'background:#24292e;color:#fff;padding:2px 6px',
    'background:#2ea043;color:#fff;padding:2px 6px;border-radius:0 3px 3px 0;font-weight:bold',
    'color:inherit',
  )
}

if (typeof window !== 'undefined') printBrowserBanner()
