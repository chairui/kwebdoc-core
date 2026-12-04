---
"@kwebdoc/core": patch
"@kwebdoc/react": patch
---

Fix React table/image floating menus not following content-area scrolling.

The menus are `position: fixed` and use viewport-space anchors computed once by
`syncState()` from `pageEl.getBoundingClientRect()`. Vue refreshes those anchors on
`scroll` (capture) / `resize`, but React had no such listener and no runtime layer,
so scrolling never produced a `stateChange` and the menus stayed at stale coordinates.

- Add `instance.refreshFloatingAnchors()` to core: recompute only `tableAnchor` /
  `imgAnchor`, skip no-op updates via numeric comparison, emit `stateChange` so
  `useSyncExternalStore` re-renders. Exposed in `index.d.ts` and `useEditorActions()`.
- `TableMenu.tsx` / `ImgMenu.tsx` register `scroll` (capture) + `resize` listeners in
  `useEffect`, matching Vue's `onScroll` (also closes open sub-panels).
- Also add the missing `vertAlign` field to Vue's reactive `ui` object so its
  typecheck passes again.

Regression: React 15/15 + Vue 7/7 new scroll-following suites; Vue 68/68, React full
suite, core smoke 27/27 and browser 8/8 all green.
