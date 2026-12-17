/// Browser storage locations supported by MSAL.js.
enum MsalCacheLocation {
  /// Stores cache entries in `window.sessionStorage` (recommended default).
  ///
  /// Cleared when the browser tab or window is closed and isolated per tab.
  sessionStorage('sessionStorage'),

  /// Stores cache entries in `window.localStorage`.
  ///
  /// Persists across tabs and browser restarts, increasing exposure if an XSS
  /// vulnerability occurs.
  localStorage('localStorage'),

  /// Stores cache entries in JavaScript memory only.
  ///
  /// Most resistant to storage-based XSS, but cleared on every full page
  /// reload (including redirect flows).
  memoryStorage('memoryStorage');

  const MsalCacheLocation(this.jsValue);

  /// The string identifier expected by `@azure/msal-browser`.
  final String jsValue;
}

/// Interactive prompt behaviour passed to Microsoft Entra sign-in requests.
enum MsalPrompt {
  /// Forces the user to enter credentials, bypassing active SSO sessions.
  login('login'),

  /// Prompts the user to pick from available Microsoft accounts.
  selectAccount('select_account'),

  /// Prompts the user to grant consent for the requested scopes.
  consent('consent'),

  /// Attempts silent authentication without showing any UI.
  none('none');

  const MsalPrompt(this.jsValue);

  /// The string value expected by `@azure/msal-browser`.
  final String jsValue;
}

/// Sign-out strategy for [MsalWeb.logout].
enum MsalLogoutMode {
  /// Clears only MSAL's local browser cache without contacting Microsoft.
  ///
  /// The user's Microsoft browser session cookie remains active; pass
  /// `prompt: MsalPrompt.selectAccount` or `MsalPrompt.login` on the next
  /// sign-in if you do not want automatic SSO re-authentication.
  local,

  /// Signs out locally and opens a Microsoft sign-out popup window.
  popup,

  /// Signs out locally and redirects the browser window to Microsoft's
  /// end-session endpoint.
  redirect,
}

/// Represents a signed-in Microsoft account cached by MSAL.js.
class MsalAccount {
  /// Creates an [MsalAccount].
  const MsalAccount({
    required this.username,
    required this.homeAccountId,
    required this.localAccountId,
    required this.tenantId,
    this.name,
    this.environment = '',
  });

  /// User principal name or email (`preferred_username` claim).
  ///
  /// Do not use this alone as a stable user identifier on your backend; use
  /// [tenantId] (`tid`) combined with [localAccountId] (`oid`).
  final String username;

  /// Display name of the user, if present in the ID token claims.
  final String? name;

  /// Unique MSAL home account identifier (`<uid>.<utid>`).
  final String homeAccountId;

  /// Tenant-specific object identifier (`oid` claim).
  final String localAccountId;

  /// Microsoft Entra directory (tenant) identifier (`tid` claim).
  final String tenantId;

  /// Identity provider host environment (for example,
  /// `login.microsoftonline.com`).
  final String environment;

  @override
  bool operator ==(Object other) =>
      identical(this, other) ||
      other is MsalAccount &&
          other.homeAccountId == homeAccountId &&
          other.localAccountId == localAccountId &&
          other.tenantId == tenantId &&
          other.username == username &&
          other.name == name &&
          other.environment == environment;

  @override
  int get hashCode => Object.hash(
        homeAccountId,
        localAccountId,
        tenantId,
        username,
        name,
        environment,
      );

  @override
  String toString() => 'MsalAccount('
      'username: $username, '
      'tenantId: $tenantId, '
      'localAccountId: $localAccountId)';
}

/// Result returned by interactive and silent MSAL authentication calls.
class MsalAuthResult {
  /// Creates an [MsalAuthResult].
  const MsalAuthResult({
    required this.idToken,
    required this.accessToken,
    required this.scopes,
    required this.account,
    this.expiresOn,
  });

  /// Raw OIDC ID token JWT, or an empty string if none was returned.
  final String idToken;

  /// Raw OAuth 2.0 access token, or an empty string if none was requested or
  /// returned.
  final String accessToken;

  /// Scopes granted for this authentication result.
  final List<String> scopes;

  /// UTC expiry time of [accessToken], if provided by MSAL.js.
  final DateTime? expiresOn;

  /// The Microsoft account associated with this authentication result.
  final MsalAccount account;

  @override
  String toString() => 'MsalAuthResult('
      'account: $account, '
      'scopes: $scopes, '
      'expiresOn: $expiresOn)';
}
