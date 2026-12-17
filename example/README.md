# `msal_web` Example

Runnable Flutter web application demonstrating popup sign-in, redirect sign-in,
silent token acquisition with interactive fallback, account inspection, and
local / popup / redirect sign-out.

## Minimal Dart usage

```dart
import 'package:msal_web/msal_web.dart';

Future<void> authenticate() async {
  if (!MsalWeb.isSupported) return;

  final msal = MsalWeb(
    MsalWebConfig(
      clientId: 'YOUR_CLIENT_ID',
      authority: 'https://login.microsoftonline.com/YOUR_TENANT_ID',
    ),
  );

  await msal.initialize();

  // Check whether this page load returned from loginRedirect().
  final redirectResult = await msal.handleRedirectResult();
  if (redirectResult != null) {
    return;
  }

  try {
    final result = await msal.loginPopup(
      scopes: const ['openid', 'profile', 'email'],
      prompt: MsalPrompt.selectAccount,
    );
    // Use result.account, result.idToken, or acquire API tokens silently.
    assert(result.account.username.isNotEmpty);
  } on MsalUserCancelledException {
    // User closed the popup.
  } on MsalPopupBlockedException {
    await msal.loginRedirect();
  }
}
```

## Running locally on a fixed port

Microsoft Entra requires an **exact** redirect URI match, so always launch
Flutter web with a fixed port (`--web-port`):

1. In Microsoft Entra ID, register `http://localhost:5000/redirect.html` under
   **Authentication → Single-page application**.
2. Run the example from this `example/` directory:

```bash
flutter run -d chrome --web-port 5000 \
  --dart-define=CLIENT_ID=YOUR_CLIENT_ID \
  --dart-define=AUTHORITY=https://login.microsoftonline.com/YOUR_TENANT_ID
```

3. Optionally pass `--dart-define=API_SCOPE=User.Read` (or your own API scope)
   to test `acquireTokenSilent` with fallback to `acquireTokenPopup`.

See [lib/main.dart](lib/main.dart) for the complete Flutter UI example.
