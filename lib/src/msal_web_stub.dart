import 'config.dart';
import 'models.dart';

/// Microsoft Entra ID (Azure AD) single sign-on client for Flutter web.
///
/// On non-web platforms this stub reports [isSupported] as `false` and throws
/// [UnsupportedError] for every method so cross-platform apps can safely
/// import `package:msal_web/msal_web.dart` without breaking mobile or desktop
/// builds.
class MsalWeb {
  /// Creates an [MsalWeb] client with the given [config].
  MsalWeb(this.config);

  /// Whether `msal_web` is supported on the current platform.
  ///
  /// Always `false` on non-web platforms and `true` on Flutter web.
  static bool get isSupported => false;

  /// The configuration passed to this client.
  final MsalWebConfig config;

  UnsupportedError _unsupported(String member) => UnsupportedError(
        'MsalWeb.$member is only supported on Flutter web. '
        'Check MsalWeb.isSupported (or kIsWeb) and use a native MSAL package '
        'such as msal_auth on mobile platforms.',
      );

  /// Initialises MSAL.js, creates the underlying `PublicClientApplication`,
  /// and processes any pending redirect result.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<void> initialize() => throw _unsupported('initialize');

  /// Returns the authentication result from a completed [loginRedirect], or
  /// `null` if no redirect sign-in occurred.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<MsalAuthResult?> handleRedirectResult() =>
      throw _unsupported('handleRedirectResult');

  /// Signs the user in interactively using a browser popup window.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<MsalAuthResult> loginPopup({
    List<String> scopes = const <String>['openid', 'profile', 'email'],
    MsalPrompt? prompt,
    String? loginHint,
  }) =>
      throw _unsupported('loginPopup');

  /// Signs the user in interactively by redirecting the current browser tab.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<void> loginRedirect({
    List<String> scopes = const <String>['openid', 'profile', 'email'],
    MsalPrompt? prompt,
    String? loginHint,
  }) =>
      throw _unsupported('loginRedirect');

  /// Acquires a token silently from cache, refresh token, or hidden iframe.
  ///
  /// Uses [account] if supplied, otherwise [activeAccount]. If no active
  /// account is set, falls back only when **exactly one** account is cached.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<MsalAuthResult> acquireTokenSilent({
    required List<String> scopes,
    MsalAccount? account,
    bool forceRefresh = false,
  }) =>
      throw _unsupported('acquireTokenSilent');

  /// Acquires a token interactively using a browser popup window.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<MsalAuthResult> acquireTokenPopup({
    required List<String> scopes,
    MsalAccount? account,
  }) =>
      throw _unsupported('acquireTokenPopup');

  /// Returns all accounts currently cached by MSAL.js.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  List<MsalAccount> getAllAccounts() => throw _unsupported('getAllAccounts');

  /// The currently active MSAL account, or `null` if none is set.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  MsalAccount? get activeAccount => throw _unsupported('activeAccount');

  /// Sets or clears the active MSAL account.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  void setActiveAccount(MsalAccount? account) =>
      throw _unsupported('setActiveAccount');

  /// Signs the user out.
  ///
  /// When [account] is omitted (`null`), clears **all** cached accounts and
  /// the active account. When [account] is supplied, signs out only that
  /// specific account.
  ///
  /// - [MsalLogoutMode.local]: clears MSAL's local cache only (no Microsoft
  ///   page is opened).
  /// - [MsalLogoutMode.popup]: clears the cache and signs out at Microsoft via
  ///   a popup window.
  /// - [MsalLogoutMode.redirect]: clears the cache and redirects the tab to
  ///   Microsoft's sign-out endpoint.
  ///
  /// Throws [UnsupportedError] on non-web platforms.
  Future<void> logout({
    MsalLogoutMode mode = MsalLogoutMode.local,
    MsalAccount? account,
  }) =>
      throw _unsupported('logout');
}
