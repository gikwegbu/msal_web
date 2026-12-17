/// Microsoft Entra ID (Azure AD) single sign-on for Flutter web via MSAL.js.
///
/// This library wraps Microsoft's official `@azure/msal-browser` JavaScript
/// library using `dart:js_interop`, with full WebAssembly (`--wasm`) support
/// and a safe non-web stub so cross-platform apps still compile on mobile and
/// desktop.
///
/// ## Quick start
///
/// ```dart
/// import 'package:msal_web/msal_web.dart';
///
/// Future<void> signInExample() async {
///   if (!MsalWeb.isSupported) return;
///
///   final msal = MsalWeb(
///     MsalWebConfig(
///       clientId: 'YOUR_CLIENT_ID',
///       authority: 'https://login.microsoftonline.com/YOUR_TENANT_ID',
///     ),
///   );
///
///   await msal.initialize();
///
///   final redirectResult = await msal.handleRedirectResult();
///   if (redirectResult != null) {
///     // Completed a redirect-based sign-in.
///     return;
///   }
///
///   try {
///     final result = await msal.loginPopup(
///       scopes: const ['openid', 'profile', 'email'],
///     );
///     // Use result.account, result.idToken, or result.accessToken.
///     assert(result.account.username.isNotEmpty);
///   } on MsalUserCancelledException {
///     // The user closed the sign-in window.
///   } on MsalPopupBlockedException {
///     // Fall back to redirect sign-in if the browser blocked popups.
///     await msal.loginRedirect();
///   }
/// }
/// ```
library;

export 'src/config.dart';
export 'src/exceptions.dart';
export 'src/models.dart';
export 'src/msal_web_stub.dart'
    if (dart.library.js_interop) 'src/msal_web_impl.dart';
