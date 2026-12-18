import 'models.dart';

/// Configuration for [MsalWeb].
///
/// Provide at least your Microsoft Entra ID application [clientId]. By default,
/// [authority] targets the multi-tenant + personal Microsoft accounts endpoint
/// (`https://login.microsoftonline.com/common`), tokens are cached in
/// `sessionStorage`, and the bundled `@azure/msal-browser` script is injected
/// automatically when `globalThis.msal` is not already present.
class MsalWebConfig {
  /// Default Microsoft Entra authority supporting work, school, and personal
  /// Microsoft accounts.
  static const String defaultAuthority =
      'https://login.microsoftonline.com/common';

  /// Default asset URL for the bundled `@azure/msal-browser` UMD script.
  static const String defaultMsalScriptUrl =
      'assets/packages/msal_web/assets/msal-browser.min.js';

  /// Creates an [MsalWebConfig] and validates its parameters.
  ///
  /// Throws an [ArgumentError] if [clientId] is empty, [authority] is not a
  /// valid `https://` URI, or any supplied redirect URI is malformed.
  MsalWebConfig({
    required this.clientId,
    this.authority = defaultAuthority,
    this.redirectUri,
    this.postLogoutRedirectUri,
    this.cacheLocation = MsalCacheLocation.sessionStorage,
    this.msalScriptUrl = defaultMsalScriptUrl,
    this.loadMsalScript = true,
    this.knownAuthorities = const <String>[],
    this.singleAccountMode = true,
  }) {
    if (clientId.trim().isEmpty) {
      throw ArgumentError.value(
        clientId,
        'clientId',
        'clientId must not be empty.',
      );
    }

    _validateHttpsUri(authority, 'authority');

    if (redirectUri != null) {
      _validateRedirectUri(redirectUri!, 'redirectUri');
    }

    if (postLogoutRedirectUri != null) {
      _validateRedirectUri(postLogoutRedirectUri!, 'postLogoutRedirectUri');
    }

    if (loadMsalScript && msalScriptUrl.trim().isEmpty) {
      throw ArgumentError.value(
        msalScriptUrl,
        'msalScriptUrl',
        'msalScriptUrl must not be empty when loadMsalScript is true.',
      );
    }
  }

  /// Application (client) ID from your Microsoft Entra app registration.
  final String clientId;

  /// Microsoft Entra authority URL.
  ///
  /// Defaults to `https://login.microsoftonline.com/common`.
  /// For single-tenant apps, use
  /// `https://login.microsoftonline.com/<TENANT_ID>`.
  final String authority;

  /// Redirect URI registered under the **Single-page application (SPA)**
  /// platform in Microsoft Entra.
  ///
  /// When omitted on the web, defaults to `<window.location.origin>/redirect.html`.
  final String? redirectUri;

  /// URI to navigate to after a full sign-out at Microsoft.
  ///
  /// When omitted on the web, defaults to `window.location.origin`.
  final String? postLogoutRedirectUri;

  /// Browser storage location used by MSAL.js for tokens and account state.
  ///
  /// Defaults to [MsalCacheLocation.sessionStorage].
  final MsalCacheLocation cacheLocation;

  /// URL of the `@azure/msal-browser` UMD script injected when
  /// [loadMsalScript] is `true` and `globalThis.msal` is undefined.
  ///
  /// Defaults to [defaultMsalScriptUrl].
  final String msalScriptUrl;

  /// Whether [MsalWeb.initialize] should inject [msalScriptUrl] automatically
  /// if `globalThis.msal` is not already loaded.
  ///
  /// Set to `false` if your app loads MSAL.js itself in `web/index.html` and
  /// you want initialisation to fail fast if it is missing.
  final bool loadMsalScript;

  /// Additional authority hostnames trusted by MSAL.js.
  ///
  /// Required for Azure AD B2C or Microsoft Entra External ID custom
  /// authorities. Empty by default.
  final List<String> knownAuthorities;

  /// Whether interactive sign-in flows (`loginPopup`, `acquireTokenPopup`, and
  /// `loginRedirect` via `handleRedirectResult`) enforce a single cached
  /// Microsoft account.
  ///
  /// Defaults to `true`: after a successful interactive sign-in, the signed-in
  /// account is set active and any other cached accounts are removed via
  /// `clearCache({ account: other })`. Set to `false` only if your app
  /// explicitly supports switching between multiple cached accounts.
  final bool singleAccountMode;

  static void _validateHttpsUri(String value, String name) {
    final uri = Uri.tryParse(value);
    if (uri == null || uri.scheme != 'https' || uri.host.isEmpty) {
      throw ArgumentError.value(
        value,
        name,
        '$name must be a valid https:// URI.',
      );
    }
  }

  static void _validateRedirectUri(String value, String name) {
    final uri = Uri.tryParse(value);
    final validScheme = uri != null &&
        (uri.scheme == 'https' || uri.scheme == 'http') &&
        uri.host.isNotEmpty;
    if (!validScheme) {
      throw ArgumentError.value(
        value,
        name,
        '$name must be a valid http:// or https:// URI.',
      );
    }
  }

  @override
  String toString() => 'MsalWebConfig('
      'clientId: $clientId, '
      'authority: $authority, '
      'redirectUri: $redirectUri, '
      'postLogoutRedirectUri: $postLogoutRedirectUri, '
      'cacheLocation: $cacheLocation, '
      'loadMsalScript: $loadMsalScript, '
      'singleAccountMode: $singleAccountMode)';
}
