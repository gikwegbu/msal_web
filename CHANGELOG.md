## 0.0.1

- Initial release of `msal_web`: web-only Microsoft Entra ID (Azure AD) single sign-on for Flutter web via `dart:js_interop`.
- Bundles `@azure/msal-browser` `5.31.2` (`msal-browser.min.js` and `msal-redirect-bridge.min.js`) with automatic script injection and CSP-strict redirect bridge templates (`assets/redirect.html` and `assets/redirect_bundled.html`).
- Supports `flutter build web` and `flutter build web --wasm`.
- Provides conditional non-web stub (`MsalWeb.isSupported == false`) so cross-platform Flutter apps compile safely on Android, iOS, and desktop.
- Implements popup sign-in, redirect sign-in (`handleRedirectResult`), silent token acquisition (`acquireTokenSilent`), interactive token popup (`acquireTokenPopup`), account inspection (`getAllAccounts`, `activeAccount`, `setActiveAccount`), and local/popup/redirect logout.
- Maps structured MSAL.js error codes (`errorCode` / `subError`) to typed Dart exceptions without string parsing.
