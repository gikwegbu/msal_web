# Contributing to `msal_web`

Thank you for your interest in contributing to `msal_web`.

## Prerequisites

- Flutter `>=3.22.0` / Dart `>=3.4.0`
- Google Chrome (for browser tests)
- Node.js / `npm` (only needed when updating the vendored `@azure/msal-browser` bundle)

## Local development checks

Before opening a pull request, run the full verification suite:

```bash
# 1. Formatting
dart format --output=none --set-exit-if-changed .

# 2. Static analysis (package, example, and hybrid example)
flutter pub get
flutter analyze
(cd example && flutter pub get && flutter analyze)
(cd example_hybrid && flutter pub get && flutter analyze)

# 3. Unit tests (VM and Chrome)
flutter test
flutter test --platform chrome

# 4. Web and Wasm builds
(cd example && flutter build web && flutter build web --wasm)

# 5. Pub.dev dry run
flutter pub publish --dry-run
```

## Coding standards

- Use UK English in documentation and comments (standard Dart/MSAL US spelling is kept for API identifiers such as `initialize()`).
- Use `dart:js_interop` and `dart:js_interop_unsafe` only — never `package:js`, `dart:html`, or `dart:js`.
- Never commit real client IDs, tenant IDs, domains, or tokens. Use placeholders such as `YOUR_CLIENT_ID` and `YOUR_TENANT_ID`.
- Document every public API member with dartdoc comments.

## Updating the vendored MSAL.js bundle

```bash
./tool/update_msal.sh <new-version>
```

Afterwards, update `THIRD_PARTY_NOTICES.md` with the new version and SHA-256
checksums, update `CHANGELOG.md`, and run the Chrome test suite.
