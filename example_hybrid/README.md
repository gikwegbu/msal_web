# Hybrid Example (`msal_web` + `msal_auth`)

Demonstrates a single Flutter codebase that uses `msal_web` on Flutter web and
`msal_auth` on Android and iOS behind an app-owned `SsoService` facade.

Because `msal_web` exports a safe non-web stub, Android and iOS builds compile
cleanly without platform-specific build hacks.

## Run on web

```bash
flutter run -d chrome --web-port 5000 \
  --dart-define=CLIENT_ID=YOUR_CLIENT_ID \
  --dart-define=AUTHORITY=https://login.microsoftonline.com/YOUR_TENANT_ID
```

## Build verification

```bash
flutter build web
flutter build apk --debug
```
