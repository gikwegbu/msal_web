import 'package:flutter/foundation.dart';
import 'package:msal_auth/msal_auth.dart' as mobile;
import 'package:msal_web/msal_web.dart' as web;

/// App-owned signed-in user model.
///
/// UI code depends only on [SsoUser] and never imports `msal_web` or
/// `msal_auth` directly.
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

/// App-owned exception thrown when the user cancels sign-in on any platform.
class SsoCancelledException implements Exception {
  const SsoCancelledException([this.message = 'Sign-in cancelled by user.']);

  final String message;

  @override
  String toString() => 'SsoCancelledException: $message';
}

/// App-owned exception thrown for non-cancellation SSO errors.
class SsoException implements Exception {
  const SsoException(this.message);

  final String message;

  @override
  String toString() => 'SsoException: $message';
}

/// Single facade for Microsoft Entra sign-in across web (`msal_web`) and
/// Android/iOS (`msal_auth`).
class SsoService {
  SsoService({
    required this.clientId,
    required this.authority,
    required this.androidRedirectUri,
    this.webScopes = const <String>['openid', 'profile', 'email'],
    this.mobileScopes = const <String>['User.Read'],
  });

  /// Shared Microsoft Entra Application (client) ID used across all platforms.
  final String clientId;

  /// Shared Microsoft Entra authority URL.
  final String authority;

  /// Native Android redirect URI (`msauth://...`); never used on web.
  final String androidRedirectUri;

  /// Scopes requested on Flutter web.
  ///
  /// Keep these explicit rather than deriving them from
  /// `defaultTargetPlatform`, which reflects the browser's host OS on web.
  final List<String> webScopes;

  /// Scopes requested on Android and iOS.
  final List<String> mobileScopes;

  web.MsalWeb? _webClient;
  mobile.SingleAccountPca? _mobileClient;

  /// Initialises the platform-appropriate MSAL client.
  Future<void> initialise() async {
    if (kIsWeb) {
      final client = web.MsalWeb(
        web.MsalWebConfig(
          clientId: clientId,
          authority: authority,
        ),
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
      appleConfig: mobile.AppleConfig(
        authority: authority,
      ),
    );
  }

  /// Signs in interactively on the active platform.
  Future<SsoUser> signIn() async {
    if (kIsWeb) {
      final client = _requireWebClient();
      try {
        final result = await client.loginPopup(
          scopes: webScopes,
          prompt: web.MsalPrompt.selectAccount,
        );
        return _fromWebResult(result);
      } on web.MsalUserCancelledException catch (e) {
        throw SsoCancelledException(e.message);
      } on web.MsalWebException catch (e) {
        throw SsoException('${e.errorCode}: ${e.message}');
      }
    }

    final client = _requireMobileClient();
    try {
      final result = await client.acquireToken(
        scopes: mobileScopes,
        prompt: mobile.Prompt.selectAccount,
      );
      return _fromMobileResult(result);
    } on mobile.MsalUserCancelException catch (e) {
      throw SsoCancelledException(e.message);
    } on mobile.MsalException catch (e) {
      throw SsoException(e.message);
    }
  }

  /// Attempts silent sign-in and returns `null` if interaction is required.
  Future<SsoUser?> signInSilent() async {
    if (kIsWeb) {
      final client = _requireWebClient();
      final redirectResult = await client.handleRedirectResult();
      if (redirectResult != null) {
        return _fromWebResult(redirectResult);
      }
      try {
        final result = await client.acquireTokenSilent(scopes: webScopes);
        return _fromWebResult(result);
      } on web.MsalInteractionRequiredException {
        return null;
      } on web.MsalWebException catch (e) {
        throw SsoException('${e.errorCode}: ${e.message}');
      }
    }

    final client = _requireMobileClient();
    try {
      final result = await client.acquireTokenSilent(scopes: mobileScopes);
      return _fromMobileResult(result);
    } on mobile.MsalUiRequiredException {
      return null;
    } on mobile.MsalNoCurrentAccountException {
      return null;
    } on mobile.MsalException catch (e) {
      throw SsoException(e.message);
    }
  }

  /// Signs out of the active platform's MSAL cache.
  Future<void> signOut() async {
    if (kIsWeb) {
      await _requireWebClient().logout(mode: web.MsalLogoutMode.local);
      return;
    }
    await _requireMobileClient().signOut();
  }

  web.MsalWeb _requireWebClient() {
    final client = _webClient;
    if (client == null) {
      throw const SsoException('Call initialise() before using SsoService.');
    }
    return client;
  }

  mobile.SingleAccountPca _requireMobileClient() {
    final client = _mobileClient;
    if (client == null) {
      throw const SsoException('Call initialise() before using SsoService.');
    }
    return client;
  }

  SsoUser _fromWebResult(web.MsalAuthResult result) => SsoUser(
        idToken: result.idToken,
        username: result.account.username,
        tenantId: result.account.tenantId,
        oid: result.account.localAccountId,
        name: result.account.name,
      );

  SsoUser _fromMobileResult(mobile.AuthenticationResult result) => SsoUser(
        idToken: result.idToken ?? '',
        username: result.account.username ?? '',
        tenantId: result.tenantId ?? '',
        oid: result.account.id,
        name: result.account.name,
      );
}
