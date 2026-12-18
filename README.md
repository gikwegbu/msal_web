# msal_web

Microsoft Entra ID (Azure AD) single sign-on for **Flutter web** apps, built directly on Microsoft's official [`@azure/msal-browser`](https://github.com/AzureAD/microsoft-authentication-library-for-js) (`v5.31.2`) through `dart:js_interop` with zero third-party Dart runtime dependencies.

## Features

- **Modern JS interop only:** written with `dart:js_interop` extension types and `dart:js_interop_unsafe` (no `package:js`, `dart:html`, or `dart:js`). Compiles cleanly with both `flutter build web` and `flutter build web --wasm`.
- **Self-hosted MSAL.js bundled in:** ships pinned `@azure/msal-browser` `5.31.2` UMD bundles (`msal-browser.min.js` and `msal-redirect-bridge.min.js`) as package assets and injects MSAL.js automatically when `globalThis.msal` is absent.
- **Safe to import on all platforms:** conditional exports (`if (dart.library.js_interop)`) provide a non-web stub where `MsalWeb.isSupported == false`, so shared mobile/desktop/web codebases compile cleanly.
- **Typed error handling:** reads structured `errorCode`, `errorMessage`, and `subError` properties from JS errors and maps them to typed Dart exceptions (`MsalUserCancelledException`, `MsalInteractionRequiredException`, `MsalPopupBlockedException`, `MsalInteractionInProgressException`).
- **Secure defaults:** uses `sessionStorage` by default, never logs tokens, and never stores tokens outside MSAL's own cache.
- **MSAL v5 Redirect Bridge:** supports Cross-Origin-Opener-Policy (COOP) environments (including Wasm deployments) and Flutter's hash-routed URLs without breaking `loginRedirect()`.

## Platform support

| Platform | Supported | Behaviour |
| --- | :---: | --- |
| **Web (JS & Wasm)** | ✅ | Full Microsoft Entra ID sign-in via `@azure/msal-browser` `5.31.2` |
| **Android** | ❌ | Compiles safely via stub (`MsalWeb.isSupported == false`; throws `UnsupportedError`) |
| **iOS** | ❌ | Compiles safely via stub (`MsalWeb.isSupported == false`; throws `UnsupportedError`) |
| **macOS** | ❌ | Compiles safely via stub (`MsalWeb.isSupported == false`; throws `UnsupportedError`) |
| **Windows** | ❌ | Compiles safely via stub (`MsalWeb.isSupported == false`; throws `UnsupportedError`) |
| **Linux** | ❌ | Compiles safely via stub (`MsalWeb.isSupported == false`; throws `UnsupportedError`) |

**Supported browsers:** current versions of Chrome, Edge, Firefox, and Safari with Web Crypto (`SubtleCrypto`) and `BroadcastChannel` support (requires HTTPS in production; `http://localhost` is treated as a secure context).

> **Note on third-party cookie blocking:** browsers such as Safari (ITP), Brave, and strict-privacy modes block third-party cookies in hidden iframes. Cached tokens and refresh-token renewal continue to work, but silent SSO via hidden iframe (`acquireTokenSilent` when no refresh token is cached) can fail with `MsalInteractionRequiredException`. Always fall back to an interactive sign-in flow when that happens.

## Install

```bash
flutter pub add msal_web
```

---

## Part 1: Register the app in Microsoft Entra

Follow these steps if you have never registered an application in Microsoft Entra ID before.

1. Sign in to the [Microsoft Entra admin centre](https://entra.microsoft.com) and go to **Identity → Applications → App registrations → New registration**.
2. Enter a **Name** for the app and choose **Supported account types**, matching the `authority` you will pass to `MsalWebConfig`:

   | Choice | Who can sign in | `authority` |
   | --- | --- | --- |
   | Single tenant | Your organisation only | `https://login.microsoftonline.com/<TENANT_ID>` |
   | Multitenant | Any work/school account | `https://login.microsoftonline.com/organizations` |
   | Multitenant + personal | Work/school + personal Microsoft accounts | `https://login.microsoftonline.com/common` |
   | Personal only | Personal Microsoft accounts | `https://login.microsoftonline.com/consumers` |

3. Under **Redirect URI**, select platform **Single-page application (SPA)** and enter your first URI (for example `http://localhost:5000/redirect.html`).
   > **Important:** You **must** choose **Single-page application (SPA)**, **not** "Web". Registering a Flutter web redirect URI under "Web" causes Entra to reject token exchanges with `AADSTS9002326`.
4. Select **Register**, then copy the **Application (client) ID** and (for single-tenant apps) the **Directory (tenant) ID** from the **Overview** page.
5. Open **Authentication → Single-page application → Add URI** and register one exact redirect URI per environment (no wildcards):

   | Environment | Redirect URI |
   | --- | --- |
   | Local development | `http://localhost:<PORT>/redirect.html` (run with `flutter run -d chrome --web-port <PORT>`) |
   | Test / staging | `https://<test-domain>/redirect.html` |
   | Production | `https://<prod-domain>/redirect.html` |

6. Under **Implicit grant and hybrid flows**, leave **Access tokens** and **ID tokens** **unticked**. MSAL.js uses the OAuth 2.0 authorisation code flow with PKCE.
7. **Front-channel logout URL** is optional; leave it blank unless your app must react to sign-out initiated from another application in the same tenant.
8. Open **API permissions**:
   - The standard OpenID Connect permissions (`openid`, `profile`, `email`, and `offline_access`) are sufficient for sign-in and ID tokens.
   - Add `User.Read` (Microsoft Graph) or your own backend API's delegated scope only if your app actually calls that API.
   - **Admin consent:** if your tenant restricts user consent or you request admin-only scopes, a tenant administrator must select **Grant admin consent** in Entra; otherwise users will see `AADSTS65001` or `AADSTS90094`.
9. Open **Token configuration → Add optional claim** if you need extra ID token claims (for example `email`).
   > **Warning:** The `email` claim in Entra ID is not guaranteed to be verified and can change over time. Never use `email` alone to identify or link users in your database; always key users by `tid` + `oid`.
10. **Environments: one registration or several?**
    - *One registration with multiple redirect URIs* is quicker to set up, but test deployments share production consents, permissions, and token audiences (`aud`), and `localhost` stays registered on the production client ID.
    - *Separate registrations per environment* isolate test from production and keep `http://localhost:<PORT>/redirect.html` on the **test** registration only. **Separate registrations for test and production are strongly recommended.**
11. **Changing domains later:** add the new `https://<new-domain>/redirect.html` URI in Entra **before** switching DNS, complete the cut-over, and remove the old URI afterwards. Entra redirect URI updates can take a few minutes to propagate.

---

## Part 2: Set up the Flutter app

### 1. Copy `redirect.html` into `web/`

`msal_web` bundles `@azure/msal-browser` `5.31.2`, which uses MSAL's lightweight **redirect bridge** (`msal-redirect-bridge.min.js`, 6.9 KB) on the redirect page. This handles popup, silent iframe, and full-page redirect flows—even when your main Flutter app uses `Cross-Origin-Opener-Policy` headers (such as Wasm builds) or hash routing (`/#/`).

Copy `assets/redirect.html` from this package into your app's `web/redirect.html` (or create `web/redirect.html` with the contents below):

```html
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Microsoft Authentication</title>
</head>
<body>
  <script src="assets/packages/msal_web/assets/msal-redirect-bridge.min.js"></script>
  <script src="assets/packages/msal_web/assets/msal-redirect-bridge-init.js"></script>
</body>
</html>
```

No inline script is used, so strict CSP (`script-src 'self'`) works without `'unsafe-inline'`. With `web/redirect.html` in place, the default `redirectUri` is automatically `https://<origin>/redirect.html`.

> **Alternative (no `web/redirect.html` copy):** You can point `MsalWebConfig.redirectUri` directly at the bundled asset URL:
> `https://<your-origin>/assets/packages/msal_web/assets/redirect_bundled.html`
> If you choose this option, you **must** register that exact asset URL under **Single-page application** in Microsoft Entra ID.

### 2. Optional: load MSAL.js in `web/index.html`

By default, `MsalWeb.initialize()` injects `assets/packages/msal_web/assets/msal-browser.min.js` automatically if `globalThis.msal` is missing. If you prefer to preload MSAL.js statically in `web/index.html`, add:

```html
<script src="assets/packages/msal_web/assets/msal-browser.min.js"></script>
```

`msal_web` detects the existing `globalThis.msal` and skips dynamic injection (you can also set `loadMsalScript: false` to fail fast if the tag is missing).

### 3. Configure per environment with `--dart-define`

Never hard-code client IDs or tenant IDs in source control. Read them via `String.fromEnvironment`:

```dart
const clientId = String.fromEnvironment('CLIENT_ID');
const authority = String.fromEnvironment(
  'AUTHORITY',
  defaultValue: 'https://login.microsoftonline.com/common',
);
```

Run locally on a fixed port matching Entra:

```bash
flutter run -d chrome --web-port 5000 \
  --dart-define=CLIENT_ID=YOUR_TEST_CLIENT_ID \
  --dart-define=AUTHORITY=https://login.microsoftonline.com/YOUR_TENANT_ID
```

Build for test vs production:

```bash
# Test / staging build
flutter build web \
  --dart-define=CLIENT_ID=YOUR_TEST_CLIENT_ID \
  --dart-define=AUTHORITY=https://login.microsoftonline.com/YOUR_TENANT_ID

# Production build (JS or Wasm)
flutter build web --wasm \
  --dart-define=CLIENT_ID=YOUR_PROD_CLIENT_ID \
  --dart-define=AUTHORITY=https://login.microsoftonline.com/YOUR_TENANT_ID
```

---

## Part 3: Usage

### Initialise at start-up (before `runApp`)

Call `initialize()` before `runApp()` so any pending `loginRedirect()` response is processed before your Flutter router modifies the URL. `initialize()` is idempotent and safe to call concurrently.

```dart
import 'package:flutter/widgets.dart';
import 'package:msal_web/msal_web.dart';

Future<void> main() async {
  WidgetsFlutterBinding.ensureInitialized();

  final msal = MsalWeb(
    MsalWebConfig(
      clientId: const String.fromEnvironment('CLIENT_ID'),
      authority: const String.fromEnvironment(
        'AUTHORITY',
        defaultValue: MsalWebConfig.defaultAuthority,
      ),
    ),
  );

  MsalAuthResult? redirectResult;
  if (MsalWeb.isSupported) {
    await msal.initialize();
    redirectResult = await msal.handleRedirectResult();
  }

  runApp(MyApp(msal: msal, initialResult: redirectResult));
}
```

### Popup sign-in

```dart
final result = await msal.loginPopup(
  scopes: const ['openid', 'profile', 'email'],
  prompt: MsalPrompt.selectAccount,
);
final account = result.account;
```

### Redirect sign-in

```dart
// Navigates the current browser tab to Microsoft Entra ID.
await msal.loginRedirect(
  scopes: const ['openid', 'profile', 'email'],
  prompt: MsalPrompt.selectAccount,
);

// After Microsoft returns to /redirect.html, the redirect bridge stores the
// response and navigates back to your app. On start-up, call:
final result = await msal.handleRedirectResult();
if (result != null) {
  // User completed redirect sign-in.
}
```

### Silent-then-interactive token acquisition

Always attempt `acquireTokenSilent()` first and fall back to `acquireTokenPopup()` (or `loginRedirect()`) only when `MsalInteractionRequiredException` is thrown:

```dart
Future<MsalAuthResult> getApiToken(MsalWeb msal, List<String> scopes) async {
  try {
    return await msal.acquireTokenSilent(scopes: scopes);
  } on MsalInteractionRequiredException {
    return msal.acquireTokenPopup(scopes: scopes);
  }
}
```

### Local vs full sign-out

```dart
// Local sign-out: clears MSAL's cache only (no Microsoft page opened).
// Note: the Microsoft browser SSO cookie remains active, so pass
// prompt: MsalPrompt.selectAccount or MsalPrompt.login on the next sign-in if
// you want to force account selection or credentials.
await msal.logout(mode: MsalLogoutMode.local);

// Full sign-out via popup (also signs out at Microsoft).
await msal.logout(mode: MsalLogoutMode.popup);

// Full sign-out via redirect (navigates tab to Microsoft, then back to
// postLogoutRedirectUri).
await msal.logout(mode: MsalLogoutMode.redirect);
```

### Error handling

```dart
try {
  final result = await msal.loginPopup();
  // Use result.
} on MsalUserCancelledException {
  // The user closed the popup window.
} on MsalPopupBlockedException {
  // Browser blocked the popup; offer or fall back to loginRedirect().
  await msal.loginRedirect();
} on MsalInteractionInProgressException {
  // Another interactive flow is already running; ignore duplicate clicks.
} on MsalInteractionRequiredException {
  // Silent flow requires interactive sign-in, MFA, or consent.
} on MsalWebException catch (e) {
  // Any other MSAL / Entra error. Inspect e.errorCode and e.message.
}
```

---

## Part 4: Using the token with your backend

Never trust claims decoded on the client alone. Your backend **must** verify every token before granting access:

1. **Validate the JWT signature** against Microsoft Entra's OpenID Connect discovery document and JWKS keys (`https://login.microsoftonline.com/<tenant>/discovery/v2.0/keys`).
2. **Verify standard claims:**
   - `aud` matches your expected application client ID (for ID tokens) or API Application ID URI / client ID (for access tokens).
   - `iss` matches your allowed tenant(s). For multi-tenant apps, substitute the token's `tid` claim into `https://login.microsoftonline.com/{tid}/v2.0` and verify against your allow-list of tenants if applicable.
   - `exp` (expiry) and `nbf` (not before) are valid with small clock skew.
3. **Identify users by `tid` + `oid`**, never by `email` or `preferred_username` alone (display names and email addresses can change or be unverified).

### ID token vs access token

- **ID token (`result.idToken`):** proves *who the user is* to your app/backend login endpoint (`aud` == your client ID). Use it when establishing your own backend session or verifying user identity.
- **Access token (`result.accessToken`):** authorises calls to a **resource API** (such as Microsoft Graph or your own registered backend API with a custom scope like `api://<API_CLIENT_ID>/access_as_user`). Do not send a Microsoft Graph access token to your own backend API—request a scope exposed by your own API instead.

### Handling backend account rejection

If Microsoft sign-in succeeds on the client but your backend rejects the account (for example, HTTP `401`/`403` because the user is not provisioned or belongs to an unapproved tenant), clear MSAL's local cache immediately before prompting the user to try another account:

```dart
await msal.logout(mode: MsalLogoutMode.local);
```

This ensures the rejected account is removed from `sessionStorage` and cannot be silently reused on a subsequent page refresh.

---

## Part 5: Security

### Storage options and XSS trade-offs

| `MsalCacheLocation` | Persistence | XSS exposure |
| --- | --- | --- |
| `sessionStorage` *(default)* | Current browser tab only; cleared when tab closes | Lower: isolated per tab and short-lived |
| `localStorage` | Shared across tabs and persists across browser restarts | Higher: any XSS script can read long-lived tokens across tabs |
| `memoryStorage` | In-memory JS only; cleared on full page reload | Lowest: never written to Web Storage, but does not survive full page reloads or `loginRedirect()` |

`sessionStorage` is the default because it balances single-tab session convenience and redirect support without persisting tokens across browser restarts.

### Sample Content-Security-Policy (CSP)

Always test your CSP in report-only mode (`Content-Security-Policy-Report-Only`) before enforcing it, as Flutter web apps vary depending on whether CanvasKit/Skwasm and fonts are self-hosted:

```text
Content-Security-Policy:
  default-src 'self';
  script-src 'self' 'wasm-unsafe-eval' https://www.gstatic.com;
  connect-src 'self' https://login.microsoftonline.com https://graph.microsoft.com https://www.gstatic.com https://fonts.gstatic.com;
  font-src 'self' https://fonts.gstatic.com;
  frame-src 'self' https://login.microsoftonline.com;
  worker-src 'self' blob:;
  style-src 'self' 'unsafe-inline';
  img-src 'self' data: blob:;
```

- Remove `https://www.gstatic.com` only if you self-host Flutter CanvasKit/Skwasm (`--no-web-resources-cdn`) **and** do not load Firebase JS SDKs (`firebase_core` / FlutterFire loads scripts from `https://www.gstatic.com` on web).
- Keep `https://fonts.gstatic.com` in both `font-src` and `connect-src` if your Flutter web app fetches Google Fonts or fallback fonts at runtime.
- Remove `https://graph.microsoft.com` if you do not call Microsoft Graph, and add your own backend API origin to `connect-src`.
- Note on header scoping: a CSP attached only to `index.html` (for example, an IIS `<location path="index.html">` block) does not govern service workers such as `firebase-messaging-sw.js`—service workers inherit CSP from their own HTTP response headers.
- Do **not** set `Cross-Origin-Opener-Policy: same-origin` on `/redirect.html` (it is safe on your main app page with MSAL v5's redirect bridge, provided `/redirect.html` omits COOP).

### Self-hosting MSAL.js vs a CDN

Microsoft **deprecated its official CDN (`alcdn.msauth.net`) after MSAL.js v2.35.0**; v3, v4, and v5 are published to npm only. `msal_web` bundles the minified UMD files from npm directly inside the package so your app self-hosts them from `'self'` with no dependency on third-party CDNs (such as jsDelivr or UNPKG) and no risk of upstream CDN outages or supply-chain tampering. If you choose to override `msalScriptUrl` with a third-party CDN, pin an exact version and use Subresource Integrity (`integrity` + `crossorigin="anonymous"`) in `web/index.html`.

### Keeping MSAL.js updated

Package maintainers can update the vendored MSAL.js version with:

```bash
./tool/update_msal.sh <version>
```

Check `THIRD_PARTY_NOTICES.md` for the currently pinned version and SHA-256 checksums.

---

## Part 6: Deployment checklist per environment

Verify every item separately for **test/staging** and **production**:

- [ ] Exact redirect URI (`https://<domain>/redirect.html`) registered under **Single-page application (SPA)** in the matching Entra app registration.
- [ ] `web/redirect.html` deployed and reachable directly at `https://<domain>/redirect.html`.
- [ ] HTTPS enabled (Web Crypto is unavailable on non-localhost HTTP).
- [ ] Content-Security-Policy tested with Flutter web + MSAL endpoints.
- [ ] `Cross-Origin-Opener-Policy` header **excluded** from `/redirect.html`.
- [ ] Correct `--dart-define=CLIENT_ID=...` and `--dart-define=AUTHORITY=...` supplied for that environment.
- [ ] Web server / CDN serves `/redirect.html` as a static file and does **not** rewrite it to `/index.html`.

### Static-file rewrite exclusions

#### Nginx

```nginx
location = /redirect.html {
    add_header Cross-Origin-Opener-Policy "unsafe-none" always;
    try_files $uri =404;
}

location / {
    try_files $uri $uri/ /index.html;
}
```

#### IIS (`web.config`)

```xml
<configuration>
  <system.webServer>
    <rewrite>
      <rules>
        <rule name="Flutter SPA fallback" stopProcessing="true">
          <match url=".*" />
          <conditions logicalGrouping="MatchAll">
            <add input="{REQUEST_FILENAME}" matchType="IsFile" negate="true" />
            <add input="{REQUEST_FILENAME}" matchType="IsDirectory" negate="true" />
            <add input="{REQUEST_URI}" pattern="^/redirect\.html$" negate="true" />
          </conditions>
          <action type="Rewrite" url="/index.html" />
        </rule>
      </rules>
    </rewrite>
  </system.webServer>
</configuration>
```

#### Firebase Hosting (`firebase.json`)

```json
{
  "hosting": {
    "public": "build/web",
    "headers": [
      {
        "source": "/redirect.html",
        "headers": [
          { "key": "Cross-Origin-Opener-Policy", "value": "unsafe-none" }
        ]
      }
    ],
    "rewrites": [
      {
        "source": "!/redirect.html",
        "destination": "/index.html"
      }
    ]
  }
}
```

---

## Troubleshooting

| Symptom / Error | Cause | Resolution |
| --- | --- | --- |
| `AADSTS50011` | Redirect URI sent by MSAL does not exactly match any URI registered in Entra | Check scheme (`http` vs `https`), host, port (`--web-port`), path (`/redirect.html`), and trailing slashes |
| `AADSTS9002326` | Redirect URI was registered under **Web** instead of **Single-page application (SPA)** | Move the redirect URI to **Authentication → Single-page application** in Entra |
| `AADSTS700054` | Implicit flow requested when implicit grant is disabled | Ensure you are using `@azure/msal-browser` v4/v5 (auth code + PKCE), not legacy MSAL v1 |
| `AADSTS65001` / `AADSTS90094` | User or tenant admin consent has not been granted for the requested scopes | Request only needed scopes, or have a tenant admin grant consent in Entra **API permissions** |
| `AADSTS50020` | User's account type is not permitted by the app registration or `authority` | Verify **Supported account types** in Entra matches `MsalWebConfig.authority` (single tenant vs `/organizations` vs `/common`) |
| `interaction_in_progress` | Another popup or redirect flow is already running (or an earlier one was interrupted) | Disable the sign-in button while busy; ensure `initialize()` ran on start-up to clear stale interaction state |
| `MsalPopupBlockedException` | Browser blocked `window.open()` (usually because `loginPopup` was not triggered directly by a user click) | Call `loginPopup()` directly from a button press handler, or catch `MsalPopupBlockedException` and fall back to `loginRedirect()` |
| Silent sign-in fails in Safari or strict privacy browsers | Third-party cookies are blocked in hidden iframes | Catch `MsalInteractionRequiredException` (`monitor_window_timeout`, `timed_out`, `interaction_required`) and fall back to interactive sign-in |
| Blank popup that never closes | `/redirect.html` is missing, rewritten to `index.html`, blocked by CSP, or served with `Cross-Origin-Opener-Policy: same-origin` | Confirm `/redirect.html` returns HTTP 200 with the redirect bridge scripts, is excluded from SPA rewrites, and has no COOP header |

---

## Part 7: Using `msal_web` alongside `msal_auth` (web + Android/iOS in one app)

Many cross-platform Flutter apps already use [`msal_auth`](https://pub.dev/packages/msal_auth) on Android and iOS and want to add Flutter web without changing mobile behaviour.

### Architecture: the `SsoService` facade pattern

- Keep one app-owned service class (`SsoService`) with `initialise()`, `signIn()`, `signInSilent()`, and `signOut()`.
- Branch on `kIsWeb`: web calls `msal_web`, while Android and iOS continue calling `msal_auth` unchanged.
- Map both libraries' results into one app-owned model (`SsoUser` with `idToken`, `username`, `tenantId`, `oid`, `name`) so UI widgets never import `msal_web` or `msal_auth`.
- Map user cancellations from both (`MsalUserCancelException` from `msal_auth` and `MsalUserCancelledException` from `msal_web`) to one app-owned `SsoCancelledException`.

### Shared Microsoft Entra configuration

- **Reuse the same Application (client) ID and `authority`/tenant** for web, Android, and iOS.
- In your *existing* Entra app registration, go to **Authentication → Add a platform → Single-page application** and add your web redirect URIs (`https://<domain>/redirect.html`). Leave your existing Android and iOS platform entries untouched.
- **Why redirect URIs cannot be shared:** native mobile platforms use custom URI schemes (`msauth://...`) handled by the OS and broker apps, which browsers cannot navigate to for SPAs; web requires `https://` (or `http://localhost`) SPA URIs.
- **Scopes caution on web:** on Flutter web, `defaultTargetPlatform` reflects the browser's host OS (`TargetPlatform.macOS`, `TargetPlatform.windows`, etc.). Never derive web scopes from `defaultTargetPlatform`—branch on `kIsWeb` first.

### Migration checklist for existing `msal_auth` apps

1. Add `msal_web` to `pubspec.yaml` (`msal_web` does **not** depend on `msal_auth`, and its non-web stub keeps Android and iOS builds green).
2. Add the **Single-page application** platform and web redirect URIs to your existing Entra app registration. Existing user and admin consents remain valid because the client ID has not changed.
3. Copy `assets/redirect.html` to `web/redirect.html`.
4. Wrap your existing `msal_auth` calls in `SsoService`, adding the `if (kIsWeb)` branch for `msal_web`. Mobile behaviour stays identical.

### Complete `SsoService` example

A full runnable multi-platform example is available in [`example_hybrid/`](https://github.com/gikwegbu/msal_web/tree/main/example_hybrid) in the repository.

```dart
import 'package:flutter/foundation.dart';
import 'package:msal_auth/msal_auth.dart' as mobile;
import 'package:msal_web/msal_web.dart' as web;

class SsoUser {
  const SsoUser({
    required this.idToken,
    required this.username,
    required this.tenantId,
    required this.oid,
    this.name,
  });

  final String idToken;
  final String username;
  final String tenantId;
  final String oid;
  final String? name;
}

class SsoCancelledException implements Exception {
  const SsoCancelledException([this.message = 'Sign-in cancelled by user.']);
  final String message;
}

class SsoException implements Exception {
  const SsoException(this.message);
  final String message;
}

class SsoService {
  SsoService({
    required this.clientId,
    required this.authority,
    required this.androidRedirectUri,
    this.webScopes = const ['openid', 'profile', 'email'],
    this.mobileScopes = const ['User.Read'],
  });

  final String clientId;
  final String authority;
  final String androidRedirectUri;
  final List<String> webScopes;
  final List<String> mobileScopes;

  web.MsalWeb? _webClient;
  mobile.SingleAccountPca? _mobileClient;

  Future<void> initialise() async {
    if (kIsWeb) {
      final client = web.MsalWeb(
        web.MsalWebConfig(clientId: clientId, authority: authority),
      );
      await client.initialize();
      _webClient = client;
      return;
    }

    _mobileClient = await mobile.SingleAccountPca.create(
      clientId: clientId,
      androidConfig: mobile.AndroidConfig(
        configFilePath: 'assets/msal_config.json',
        redirectUri: androidRedirectUri,
      ),
      appleConfig: mobile.AppleConfig(authority: authority),
    );
  }

  Future<SsoUser> signIn() async {
    if (kIsWeb) {
      try {
        final result = await _webClient!.loginPopup(
          scopes: webScopes,
          prompt: web.MsalPrompt.selectAccount,
        );
        return SsoUser(
          idToken: result.idToken,
          username: result.account.username,
          tenantId: result.account.tenantId,
          oid: result.account.localAccountId,
          name: result.account.name,
        );
      } on web.MsalUserCancelledException catch (e) {
        throw SsoCancelledException(e.message);
      } on web.MsalWebException catch (e) {
        throw SsoException('${e.errorCode}: ${e.message}');
      }
    }

    try {
      final result = await _mobileClient!.acquireToken(
        scopes: mobileScopes,
        prompt: mobile.Prompt.selectAccount,
      );
      return SsoUser(
        idToken: result.idToken ?? '',
        username: result.account.username ?? '',
        tenantId: result.tenantId ?? '',
        oid: result.account.id,
        name: result.account.name,
      );
    } on mobile.MsalUserCancelException catch (e) {
      throw SsoCancelledException(e.message);
    } on mobile.MsalException catch (e) {
      throw SsoException(e.message);
    }
  }

  Future<SsoUser?> signInSilent() async {
    if (kIsWeb) {
      final redirectResult = await _webClient!.handleRedirectResult();
      if (redirectResult != null) {
        return SsoUser(
          idToken: redirectResult.idToken,
          username: redirectResult.account.username,
          tenantId: redirectResult.account.tenantId,
          oid: redirectResult.account.localAccountId,
          name: redirectResult.account.name,
        );
      }
      try {
        final result = await _webClient!.acquireTokenSilent(scopes: webScopes);
        return SsoUser(
          idToken: result.idToken,
          username: result.account.username,
          tenantId: result.account.tenantId,
          oid: result.account.localAccountId,
          name: result.account.name,
        );
      } on web.MsalInteractionRequiredException {
        return null;
      } on web.MsalWebException catch (e) {
        throw SsoException('${e.errorCode}: ${e.message}');
      }
    }

    try {
      final result = await _mobileClient!.acquireTokenSilent(
        scopes: mobileScopes,
      );
      return SsoUser(
        idToken: result.idToken ?? '',
        username: result.account.username ?? '',
        tenantId: result.tenantId ?? '',
        oid: result.account.id,
        name: result.account.name,
      );
    } on mobile.MsalUiRequiredException {
      return null;
    } on mobile.MsalNoCurrentAccountException {
      return null;
    } on mobile.MsalException catch (e) {
      throw SsoException(e.message);
    }
  }

  Future<void> signOut() async {
    if (kIsWeb) {
      await _webClient!.logout(mode: web.MsalLogoutMode.local);
      return;
    }
    await _mobileClient!.signOut();
  }
}
```

---

## FAQ

**Does `msal_web` support Android, iOS, or desktop?**
No. `msal_web` is intentionally web-only. Use a native MSAL package such as `msal_auth` on mobile; `msal_web`'s conditional stub ensures non-web builds still compile cleanly (see Part 7).

**Does it support Azure AD B2C or Microsoft Entra External ID?**
`MsalWebConfig` exposes `authority` and `knownAuthorities` so custom B2C / External ID authorities can be configured and passed through to MSAL.js. However, policy-switching flows (such as password-reset error handling `AADB2C90118`) and External ID native auth endpoints are not specifically tested or wrapped—only standard Microsoft Entra ID OIDC/OAuth 2.0 flows are verified.

**Does it support Flutter WebAssembly (`flutter build web --wasm`)?**
Yes. `msal_web` uses only `dart:js_interop` and `dart:js_interop_unsafe` (zero `dart:html`, `dart:js`, or `package:js`) and ships MSAL.js v5's redirect bridge, which supports COOP-enabled Wasm deployments.

**Can I use `msal_web` alongside other auth packages (such as `firebase_auth` or `msal_auth`)?**
Yes. `msal_web` has no dependency on any other auth package and does not mutate global state beyond loading `globalThis.msal` if not already loaded.

---

## Licence and third-party notices

`msal_web` is released under the [MIT Licence](LICENSE).

This package bundles unmodified minified browser builds of Microsoft's `@azure/msal-browser` (`5.31.2`), also licensed under the MIT Licence. See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for the full licence text and SHA-256 checksums.
