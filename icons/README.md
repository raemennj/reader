# AA Study Library icon and installation assets

The approved Home Screen mockup was redrawn as a crisp vector (not enlarged from the small screenshot). The white background is opaque and unrounded; operating systems apply their own corner masks. The maskable artwork is deliberately inset to protect the emblem and lines. 

- iOS/iPadOS: Safari Share → Add to Home Screen; use Open as Web App if offered.
- Android: Chrome menu → Install app or Add to Home screen.
- Desktop: Chrome/Edge install control or Safari on macOS File → Add to Dock (where supported).
- Existing shortcuts may retain old icons; remove and re-add only if needed. Do not clear site data if you want to preserve saved notes.

The manifest uses relative URLs so it works under /reader/ on GitHub Pages. No orientation lock or zoom restriction is imposed. The service worker uses network-first requests; previously fetched same-origin resources can be available offline. External literature feeds and fonts are not cached by this worker. Offline availability of the complete library is not guaranteed.
