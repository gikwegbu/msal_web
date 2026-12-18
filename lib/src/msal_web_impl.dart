import 'dart:js_interop';

import 'config.dart';
import 'exceptions.dart';
import 'interop/msal_js.dart';
import 'models.dart';
import 'script_loader.dart';

/// Microsoft Entra ID (Azure AD) single sign-on client for Flutter web.
///
/// Wraps Microsoft's official `@azure/msal-browser` library via
/// `dart:js_interop`. Call [initialize] once at application start-up (before
/// calling any other method).
class MsalWeb {
  /// Creates an [MsalWeb] client with the given [config].
  MsalWeb(this.config);

  /// Whether `msal_web` is supported on the current platform.
  ///
  /// Always `true` on Flutter web and `false` on non-web platforms.
  static bool get isSupported => true;

  /// The configuration passed to this client.
  final MsalWebConfig config;

  JsPublicClientApplication? _pca;
  Future<void>? _initFuture;
  bool _isInitialized = false;
  MsalAuthResult? _redirectResult;

  /// Initialises MSAL.js, creates the `PublicClientApplication`, and awaits
  /// `handleRedirectPromise()`.
  ///
  /// This method is idempotent and safe to call concurrently: parallel callers
  /// share the same in-flight [Future]. If a previous initialisation attempt
  /// failed, calling [initialize] again retries initialisation.
  Future<void> initialize() {
    if (_isInitialized) {
      return Future<void>.value();
    }
    final inFlight = _initFuture;
    if (inFlight != null) {
      return inFlight;
    }

    final future = _doInitialize();
    _initFuture = future;
    return future.catchError((Object error, StackTrace stackTrace) {
      _initFuture = null;
      _pca = null;
      _isInitialized = false;
      Error.throwWithStackTrace(error, stackTrace);
    });
  }

  Future<void> _doInitialize() async {
    await ensureMsalScriptLoaded(
      scriptUrl: config.msalScriptUrl,
      loadMsalScript: config.loadMsalScript,
    );

    final msal = getMsalNamespace();
    if (msal == null) {
      throw const MsalWebException(
        errorCode: 'msal_not_loaded',
        message:
            'globalThis.msal is unavailable after script loading completed.',
      );
    }

    final origin = getWindowOrigin();
    final redirectUri = config.redirectUri ?? '$origin/redirect.html';
    final postLogoutRedirectUri = config.postLogoutRedirectUri ?? origin;

    final authConfig = config.knownAuthorities.isEmpty
        ? JsMsalAuthConfig(
            clientId: config.clientId,
            authority: config.authority,
            redirectUri: redirectUri,
            postLogoutRedirectUri: postLogoutRedirectUri,
          )
        : JsMsalAuthConfig(
            clientId: config.clientId,
            authority: config.authority,
            redirectUri: redirectUri,
            postLogoutRedirectUri: postLogoutRedirectUri,
            knownAuthorities: toJsStringArray(config.knownAuthorities),
          );
    final cacheConfig = JsMsalCacheConfig(
      cacheLocation: config.cacheLocation.jsValue,
    );
    final jsConfig = JsMsalConfig(auth: authConfig, cache: cacheConfig);

    final pca = msal.createPublicClientApplication(jsConfig);
    await awaitMsalVoid(pca.initialize());

    final jsRedirectResult = await awaitMsalNullableAuthResult(
      pca.handleRedirectPromise(),
    );
    if (jsRedirectResult != null) {
      final result = _fromJsAuthResult(jsRedirectResult);
      _redirectResult = result;
      if (jsRedirectResult.account != null) {
        await _activateAccount(pca, jsRedirectResult.account!);
      }
    }

    _pca = pca;
    _isInitialized = true;
  }

  /// Returns the authentication result from a completed [loginRedirect], or
  /// `null` if no redirect sign-in occurred on this page load.
  ///
  /// Ensures [initialize] has completed first and returns the result captured
  /// during MSAL's `handleRedirectPromise()` call.
  Future<MsalAuthResult?> handleRedirectResult() async {
    await initialize();
    return _redirectResult;
  }

  /// Signs the user in interactively using a browser popup window.
  ///
  /// Throws [MsalUserCancelledException] if the user closes the popup,
  /// [MsalPopupBlockedException] if the browser blocks the popup, or
  /// [MsalInteractionInProgressException] if another interaction is running.
  Future<MsalAuthResult> loginPopup({
    List<String> scopes = const <String>['openid', 'profile', 'email'],
    MsalPrompt? prompt,
    String? loginHint,
  }) async {
    final pca = _requireInitialized();
    final request = _buildPopupRequest(
      scopes: scopes,
      prompt: prompt,
      loginHint: loginHint,
    );
    final jsResult = await awaitMsalAuthResult(pca.loginPopup(request));
    if (jsResult.account != null) {
      await _activateAccount(pca, jsResult.account!);
    }
    return _fromJsAuthResult(jsResult);
  }

  /// Signs the user in interactively by redirecting the current browser window
  /// to Microsoft Entra ID.
  ///
  /// After Microsoft redirects back to your app, call [initialize] and
  /// [handleRedirectResult] on start-up to retrieve the [MsalAuthResult].
  Future<void> loginRedirect({
    List<String> scopes = const <String>['openid', 'profile', 'email'],
    MsalPrompt? prompt,
    String? loginHint,
  }) async {
    final pca = _requireInitialized();
    final request = _buildRedirectRequest(
      scopes: scopes,
      prompt: prompt,
      loginHint: loginHint,
    );
    await awaitMsalVoid(pca.loginRedirect(request));
  }

  /// Acquires a token silently from cache, refresh token, or hidden iframe.
  ///
  /// Uses [account] if supplied, otherwise [activeAccount]. If no active
  /// account is set, falls back only when **exactly one** account is cached
  /// (activating it first). Throws [MsalInteractionRequiredException] when no
  /// unambiguous account is cached or when user interaction (sign-in, MFA,
  /// consent) is required.
  Future<MsalAuthResult> acquireTokenSilent({
    required List<String> scopes,
    MsalAccount? account,
    bool forceRefresh = false,
  }) async {
    final pca = _requireInitialized();
    final jsAccount = _resolveJsAccount(pca, account);
    if (jsAccount == null) {
      throw const MsalInteractionRequiredException(
        errorCode: 'no_account_error',
        message:
            'No cached Microsoft account found. Sign in interactively before '
            'calling acquireTokenSilent().',
      );
    }
    final request = JsMsalSilentRequest(
      scopes: toJsStringArray(scopes),
      account: jsAccount,
      forceRefresh: forceRefresh,
    );
    final jsResult = await awaitMsalAuthResult(pca.acquireTokenSilent(request));
    return _fromJsAuthResult(jsResult);
  }

  /// Acquires a token interactively using a browser popup window.
  ///
  /// Typically called as a fallback after [acquireTokenSilent] throws
  /// [MsalInteractionRequiredException].
  Future<MsalAuthResult> acquireTokenPopup({
    required List<String> scopes,
    MsalAccount? account,
  }) async {
    final pca = _requireInitialized();
    final jsAccount = account != null ? _resolveJsAccount(pca, account) : null;
    final request = _buildPopupRequest(
      scopes: scopes,
      account: jsAccount,
    );
    final jsResult = await awaitMsalAuthResult(pca.acquireTokenPopup(request));
    if (jsResult.account != null) {
      await _activateAccount(pca, jsResult.account!);
    }
    return _fromJsAuthResult(jsResult);
  }

  /// Returns all accounts currently held in MSAL's browser cache.
  List<MsalAccount> getAllAccounts() {
    final pca = _requireInitialized();
    final accounts = pca.getAllAccounts().toDart;
    return accounts.map(_fromJsAccount).toList(growable: false);
  }

  /// The currently active MSAL account, or `null` if none is set.
  MsalAccount? get activeAccount {
    final pca = _requireInitialized();
    final account = pca.getActiveAccount();
    return account != null ? _fromJsAccount(account) : null;
  }

  /// Sets or clears the active MSAL account.
  void setActiveAccount(MsalAccount? account) {
    final pca = _requireInitialized();
    if (account == null) {
      pca.setActiveAccount(null);
      return;
    }
    pca.setActiveAccount(_lookupOrConstructJsAccount(pca, account));
  }

  /// Signs the user out.
  ///
  /// When [account] is omitted (`null`), clears **all** cached accounts and
  /// the active account. When [account] is supplied, signs out only that
  /// specific account.
  ///
  /// - [MsalLogoutMode.local]: clears MSAL's browser cache only via
  ///   `clearCache()` without navigating to Microsoft.
  /// - [MsalLogoutMode.popup]: clears the cache and opens Microsoft's sign-out
  ///   page in a popup window.
  /// - [MsalLogoutMode.redirect]: clears the cache and redirects the browser
  ///   to Microsoft's sign-out endpoint.
  Future<void> logout({
    MsalLogoutMode mode = MsalLogoutMode.local,
    MsalAccount? account,
  }) async {
    final pca = _requireInitialized();
    final jsAccount =
        account != null ? _lookupOrConstructJsAccount(pca, account) : null;
    final postLogoutRedirectUri =
        config.postLogoutRedirectUri ?? getWindowOrigin();

    switch (mode) {
      case MsalLogoutMode.local:
        await awaitMsalVoid(
          jsAccount != null
              ? pca.clearCache(JsMsalClearCacheRequest(account: jsAccount))
              : pca.clearCache(),
        );
        _clearActiveIfMatching(pca, account);
        _redirectResult = null;
      case MsalLogoutMode.popup:
        // Do not await before logoutPopup so browsers (especially Safari) do
        // not block the popup window.
        await awaitMsalVoid(
          pca.logoutPopup(
            jsAccount != null
                ? JsMsalEndSessionPopupRequest(
                    account: jsAccount,
                    postLogoutRedirectUri: postLogoutRedirectUri,
                  )
                : JsMsalEndSessionPopupRequest(
                    postLogoutRedirectUri: postLogoutRedirectUri,
                  ),
          ),
        );
        if (jsAccount == null && pca.getAllAccounts().toDart.isNotEmpty) {
          await awaitMsalVoid(pca.clearCache());
        }
        _clearActiveIfMatching(pca, account);
        _redirectResult = null;
      case MsalLogoutMode.redirect:
        if (jsAccount == null) {
          final activeHomeId = pca.getActiveAccount()?.homeAccountId;
          final all = pca.getAllAccounts().toDart;
          for (final cached in all) {
            if (activeHomeId != null && cached.homeAccountId == activeHomeId) {
              continue;
            }
            if (all.length > 1) {
              await awaitMsalVoid(
                pca.clearCache(JsMsalClearCacheRequest(account: cached)),
              );
            }
          }
        }
        _redirectResult = null;
        await awaitMsalVoid(
          pca.logoutRedirect(
            jsAccount != null
                ? JsMsalEndSessionRequest(
                    account: jsAccount,
                    postLogoutRedirectUri: postLogoutRedirectUri,
                  )
                : JsMsalEndSessionRequest(
                    postLogoutRedirectUri: postLogoutRedirectUri,
                  ),
          ),
        );
    }
  }

  JsMsalPopupRequest _buildPopupRequest({
    required List<String> scopes,
    MsalPrompt? prompt,
    String? loginHint,
    JsMsalAccountInfo? account,
  }) {
    final jsScopes = toJsStringArray(scopes);
    if (prompt != null && loginHint != null && account != null) {
      return JsMsalPopupRequest(
        scopes: jsScopes,
        prompt: prompt.jsValue,
        loginHint: loginHint,
        account: account,
      );
    }
    if (prompt != null && loginHint != null) {
      return JsMsalPopupRequest(
        scopes: jsScopes,
        prompt: prompt.jsValue,
        loginHint: loginHint,
      );
    }
    if (prompt != null && account != null) {
      return JsMsalPopupRequest(
        scopes: jsScopes,
        prompt: prompt.jsValue,
        account: account,
      );
    }
    if (loginHint != null && account != null) {
      return JsMsalPopupRequest(
        scopes: jsScopes,
        loginHint: loginHint,
        account: account,
      );
    }
    if (prompt != null) {
      return JsMsalPopupRequest(scopes: jsScopes, prompt: prompt.jsValue);
    }
    if (loginHint != null) {
      return JsMsalPopupRequest(scopes: jsScopes, loginHint: loginHint);
    }
    if (account != null) {
      return JsMsalPopupRequest(scopes: jsScopes, account: account);
    }
    return JsMsalPopupRequest(scopes: jsScopes);
  }

  JsMsalRedirectRequest _buildRedirectRequest({
    required List<String> scopes,
    MsalPrompt? prompt,
    String? loginHint,
  }) {
    final jsScopes = toJsStringArray(scopes);
    if (prompt != null && loginHint != null) {
      return JsMsalRedirectRequest(
        scopes: jsScopes,
        prompt: prompt.jsValue,
        loginHint: loginHint,
      );
    }
    if (prompt != null) {
      return JsMsalRedirectRequest(scopes: jsScopes, prompt: prompt.jsValue);
    }
    if (loginHint != null) {
      return JsMsalRedirectRequest(scopes: jsScopes, loginHint: loginHint);
    }
    return JsMsalRedirectRequest(scopes: jsScopes);
  }

  JsPublicClientApplication _requireInitialized() {
    final pca = _pca;
    if (!_isInitialized || pca == null) {
      throw const MsalWebException(
        errorCode: 'uninitialized_public_client_application',
        message: 'MsalWeb.initialize() must complete before calling this '
            'method.',
      );
    }
    return pca;
  }

  Future<void> _activateAccount(
    JsPublicClientApplication pca,
    JsMsalAccountInfo signedInAccount,
  ) async {
    pca.setActiveAccount(signedInAccount);
    if (!config.singleAccountMode) {
      return;
    }

    final signedInHomeId = signedInAccount.homeAccountId;
    final allAccounts = pca.getAllAccounts().toDart;
    for (final other in allAccounts) {
      if (other.homeAccountId != signedInHomeId) {
        await awaitMsalVoid(
          pca.clearCache(JsMsalClearCacheRequest(account: other)),
        );
      }
    }
    pca.setActiveAccount(signedInAccount);
  }

  void _clearActiveIfMatching(
    JsPublicClientApplication pca,
    MsalAccount? targetAccount,
  ) {
    if (targetAccount == null) {
      pca.setActiveAccount(null);
      return;
    }
    final active = pca.getActiveAccount();
    if (active != null && active.homeAccountId == targetAccount.homeAccountId) {
      pca.setActiveAccount(null);
    }
  }

  JsMsalAccountInfo? _resolveJsAccount(
    JsPublicClientApplication pca,
    MsalAccount? account,
  ) {
    if (account != null) {
      return _lookupOrConstructJsAccount(pca, account);
    }
    final active = pca.getActiveAccount();
    if (active != null) {
      return active;
    }
    final all = pca.getAllAccounts().toDart;
    if (all.length == 1) {
      pca.setActiveAccount(all.single);
      return all.single;
    }
    return null;
  }

  JsMsalAccountInfo _lookupOrConstructJsAccount(
    JsPublicClientApplication pca,
    MsalAccount account,
  ) {
    final found = pca.getAccount(
      JsMsalAccountFilter(homeAccountId: account.homeAccountId),
    );
    if (found != null) {
      return found;
    }
    if (account.name != null) {
      return JsMsalAccountInfo(
        homeAccountId: account.homeAccountId,
        environment: account.environment,
        tenantId: account.tenantId,
        username: account.username,
        localAccountId: account.localAccountId,
        name: account.name,
      );
    }
    return JsMsalAccountInfo(
      homeAccountId: account.homeAccountId,
      environment: account.environment,
      tenantId: account.tenantId,
      username: account.username,
      localAccountId: account.localAccountId,
    );
  }

  MsalAccount _fromJsAccount(JsMsalAccountInfo js) => MsalAccount(
        username: js.username ?? '',
        name: js.name,
        homeAccountId: js.homeAccountId ?? '',
        localAccountId: js.localAccountId ?? '',
        tenantId: js.tenantId ?? '',
        environment: js.environment ?? '',
      );

  MsalAuthResult _fromJsAuthResult(JsMsalAuthResult js) {
    final jsAccount = js.account;
    if (jsAccount == null) {
      throw const MsalWebException(
        errorCode: 'no_account_error',
        message: 'MSAL authentication result did not contain an account.',
      );
    }

    final scopes = js.scopes?.toDart
            .map((JSString s) => s.toDart)
            .toList(growable: false) ??
        const <String>[];

    final jsExpiresOn = js.expiresOn;
    final expiresOn = jsExpiresOn != null
        ? DateTime.fromMillisecondsSinceEpoch(
            jsExpiresOn.getTime().toDartInt,
            isUtc: true,
          )
        : null;

    return MsalAuthResult(
      idToken: js.idToken ?? '',
      accessToken: js.accessToken ?? '',
      scopes: scopes,
      expiresOn: expiresOn,
      account: _fromJsAccount(jsAccount),
    );
  }
}
