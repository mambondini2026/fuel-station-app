---
name: pwa-cache-bump
description: Ensure APP_VERSION and the Service Worker cache version are incremented every time index.html is modified so offline mobile clients receive updates immediately.
---

# PWA Cache & Version Bump Checklist

Whenever `index.html` is edited (UI, bug fix, calculation, or formatting change):

1. **Increment `APP_VERSION`:**
   - Bump `APP_VERSION` in `index.html` (e.g., `v2.8` -> `v2.9`) so the `⚙ Data` tab displays the new version clearly.
2. **Verify Service Worker Cache Refresh:**
   - Confirm the inline Service Worker registration/blob cache key derives dynamically from `APP_VERSION` (or update its cache name string to match the new `APP_VERSION`) so old cached assets purge on next online load.
3. **Update `AGENTS.md`:**
   - Update the current `APP_VERSION` reference in `AGENTS.md` to match `index.html`.
4. **Pre-Commit Verification:**
   - Check for syntax errors and run `git diff` to verify zero secrets or Web App URLs are present before committing and pushing to `origin main`.
