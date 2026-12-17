import 'dart:async';
import 'dart:js_interop';
import 'dart:js_interop_unsafe';

import '../exceptions.dart';

/// Reads `globalThis.msal` if `@azure/msal-browser` has been loaded.
JsMsalNamespace? getMsalNamespace() {
  final value = globalContext.getProperty<JSAny?>('msal'.toJS);
  if (value == null || !value.isA<JSObject>()) {
    return null;
  }
  return JsMsalNamespace._(value as JSObject);
}

/// Top-level UMD namespace exposed on `globalThis.msal` by
/// `@azure/msal-browser`.
extension type JsMsalNamespace._(JSObject _) implements JSObject {
  /// Constructs a `PublicClientApplication` instance from [config].
  JsPublicClientApplication createPublicClientApplication(
    JsMsalConfig config,
  ) {
    final ctor = getProperty<JSAny?>('PublicClientApplication'.toJS);
    if (ctor == null || !ctor.isA<JSFunction>()) {
      throw const MsalWebException(
        errorCode: 'msal_not_loaded',
        message:
            'globalThis.msal.PublicClientApplication is unavailable. Ensure '
            '@azure/msal-browser is loaded before calling initialize().',
      );
    }
    final instance = (ctor as JSFunction).callAsConstructor<JSObject>(config);
    return JsPublicClientApplication._(instance);
  }
}

/// Object literal for MSAL `Configuration`.
extension type JsMsalConfig._(JSObject _) implements JSObject {
  /// Creates a JS configuration object for `PublicClientApplication`.
  external factory JsMsalConfig({
    required JsMsalAuthConfig auth,
    required JsMsalCacheConfig cache,
  });
}

/// Object literal for MSAL `BrowserAuthOptions`.
extension type JsMsalAuthConfig._(JSObject _) implements JSObject {
  /// Creates the `auth` section of an MSAL configuration object.
  external factory JsMsalAuthConfig({
    required String clientId,
    required String authority,
    required String redirectUri,
    required String postLogoutRedirectUri,
    JSArray<JSString>? knownAuthorities,
  });
}

/// Object literal for MSAL `CacheOptions`.
extension type JsMsalCacheConfig._(JSObject _) implements JSObject {
  /// Creates the `cache` section of an MSAL configuration object.
  external factory JsMsalCacheConfig({
    required String cacheLocation,
  });
}

/// Object literal for MSAL `AccountFilter`.
extension type JsMsalAccountFilter._(JSObject _) implements JSObject {
  /// Creates an account filter matching by `homeAccountId`.
  external factory JsMsalAccountFilter({
    required String homeAccountId,
  });
}

/// Object literal for MSAL `PopupRequest`.
extension type JsMsalPopupRequest._(JSObject _) implements JSObject {
  /// Creates a popup token/login request object.
  external factory JsMsalPopupRequest({
    required JSArray<JSString> scopes,
    String? prompt,
    String? loginHint,
    JsMsalAccountInfo? account,
  });
}

/// Object literal for MSAL `RedirectRequest`.
extension type JsMsalRedirectRequest._(JSObject _) implements JSObject {
  /// Creates a redirect login request object.
  external factory JsMsalRedirectRequest({
    required JSArray<JSString> scopes,
    String? prompt,
    String? loginHint,
    JsMsalAccountInfo? account,
  });
}

/// Object literal for MSAL `SilentRequest`.
extension type JsMsalSilentRequest._(JSObject _) implements JSObject {
  /// Creates a silent token acquisition request object.
  external factory JsMsalSilentRequest({
    required JSArray<JSString> scopes,
    JsMsalAccountInfo? account,
    bool forceRefresh,
  });
}

/// Object literal for MSAL `ClearCacheRequest`.
extension type JsMsalClearCacheRequest._(JSObject _) implements JSObject {
  /// Creates a local cache-clearing request.
  external factory JsMsalClearCacheRequest({
    JsMsalAccountInfo? account,
  });
}

/// Object literal for MSAL `EndSessionRequest`.
extension type JsMsalEndSessionRequest._(JSObject _) implements JSObject {
  /// Creates a redirect logout request.
  external factory JsMsalEndSessionRequest({
    JsMsalAccountInfo? account,
    String? postLogoutRedirectUri,
  });
}

/// Object literal for MSAL `EndSessionPopupRequest`.
extension type JsMsalEndSessionPopupRequest._(JSObject _) implements JSObject {
  /// Creates a popup logout request.
  external factory JsMsalEndSessionPopupRequest({
    JsMsalAccountInfo? account,
    String? postLogoutRedirectUri,
    String? mainWindowRedirectUri,
  });
}

/// Interop view of MSAL `AccountInfo`.
extension type JsMsalAccountInfo._(JSObject _) implements JSObject {
  /// Creates an `AccountInfo` object literal (used primarily as a fallback).
  external factory JsMsalAccountInfo({
    required String homeAccountId,
    required String environment,
    required String tenantId,
    required String username,
    required String localAccountId,
    String? name,
  });

  /// User principal name or email (`preferred_username`).
  external String? get username;

  /// Display name of the account, if available.
  external String? get name;

  /// Unique home account identifier.
  external String? get homeAccountId;

  /// Tenant-local object identifier (`oid`).
  external String? get localAccountId;

  /// Tenant identifier (`tid`).
  external String? get tenantId;

  /// Identity provider environment host.
  external String? get environment;
}

/// Interop view of a JavaScript `Date`.
extension type JsDate._(JSObject _) implements JSObject {
  /// Milliseconds since the Unix epoch.
  external JSNumber getTime();
}

/// Interop view of MSAL `AuthenticationResult`.
extension type JsMsalAuthResult._(JSObject _) implements JSObject {
  /// Raw OIDC ID token string.
  external String? get idToken;

  /// Raw OAuth 2.0 access token string.
  external String? get accessToken;

  /// Granted scopes array.
  external JSArray<JSString>? get scopes;

  /// Access token expiry date, if provided.
  external JsDate? get expiresOn;

  /// Account associated with the authentication result.
  external JsMsalAccountInfo? get account;
}

/// Interop view of an MSAL `PublicClientApplication` instance.
extension type JsPublicClientApplication._(JSObject _) implements JSObject {
  /// Initialises the `PublicClientApplication` instance.
  external JSPromise<JSAny?> initialize();

  /// Processes any pending redirect authentication response.
  external JSPromise<JsMsalAuthResult?> handleRedirectPromise();

  /// Signs in interactively via a popup window.
  external JSPromise<JsMsalAuthResult> loginPopup([
    JsMsalPopupRequest? request,
  ]);

  /// Signs in interactively by redirecting the current window.
  external JSPromise<JSAny?> loginRedirect([
    JsMsalRedirectRequest? request,
  ]);

  /// Acquires a token silently from cache, refresh token, or hidden iframe.
  external JSPromise<JsMsalAuthResult> acquireTokenSilent(
    JsMsalSilentRequest request,
  );

  /// Acquires a token interactively via a popup window.
  external JSPromise<JsMsalAuthResult> acquireTokenPopup(
    JsMsalPopupRequest request,
  );

  /// Returns all accounts currently held in MSAL's browser cache.
  external JSArray<JsMsalAccountInfo> getAllAccounts();

  /// Returns the first cached account matching [filter], or `null`.
  external JsMsalAccountInfo? getAccount(JsMsalAccountFilter filter);

  /// Returns the currently active account, or `null`.
  external JsMsalAccountInfo? getActiveAccount();

  /// Sets or clears the active account in MSAL.
  external void setActiveAccount(JsMsalAccountInfo? account);

  /// Clears MSAL's local cache without navigating to Microsoft.
  external JSPromise<JSAny?> clearCache([JsMsalClearCacheRequest? request]);

  /// Signs out locally and opens Microsoft's sign-out page in a popup.
  external JSPromise<JSAny?> logoutPopup([
    JsMsalEndSessionPopupRequest? request,
  ]);

  /// Signs out locally and redirects the browser to Microsoft's sign-out page.
  external JSPromise<JSAny?> logoutRedirect([
    JsMsalEndSessionRequest? request,
  ]);
}

/// Minimal `Promise.then` wrapper used so rejection reasons arrive typed as
/// `JSAny?` on both `dart2js` and `dart2wasm`.
extension type _JsThenable._(JSObject _) implements JSObject {
  external void then(JSFunction onFulfilled, JSFunction onRejected);
}

/// Awaits a void-returning MSAL [JSPromise] and converts JS rejections to typed
/// [MsalWebException] instances without string parsing.
Future<void> awaitMsalVoid(JSPromise<JSAny?> promise) {
  final completer = Completer<void>();
  _JsThenable._(promise).then(
    ((JSAny? _) {
      if (!completer.isCompleted) {
        completer.complete();
      }
    }).toJS,
    ((JSAny? reason) {
      if (!completer.isCompleted) {
        completer.completeError(extractMsalException(reason));
      }
    }).toJS,
  );
  return completer.future;
}

/// Awaits an MSAL [JSPromise] that resolves to a non-null [JsMsalAuthResult].
Future<JsMsalAuthResult> awaitMsalAuthResult(
  JSPromise<JsMsalAuthResult> promise,
) {
  final completer = Completer<JsMsalAuthResult>();
  _JsThenable._(promise).then(
    ((JsMsalAuthResult value) {
      if (!completer.isCompleted) {
        completer.complete(value);
      }
    }).toJS,
    ((JSAny? reason) {
      if (!completer.isCompleted) {
        completer.completeError(extractMsalException(reason));
      }
    }).toJS,
  );
  return completer.future;
}

/// Awaits an MSAL [JSPromise] that resolves to a nullable [JsMsalAuthResult].
Future<JsMsalAuthResult?> awaitMsalNullableAuthResult(
  JSPromise<JsMsalAuthResult?> promise,
) {
  final completer = Completer<JsMsalAuthResult?>();
  _JsThenable._(promise).then(
    ((JsMsalAuthResult? value) {
      if (!completer.isCompleted) {
        completer.complete(value);
      }
    }).toJS,
    ((JSAny? reason) {
      if (!completer.isCompleted) {
        completer.completeError(extractMsalException(reason));
      }
    }).toJS,
  );
  return completer.future;
}

/// Converts a Dart `List<String>` into a `JSArray<JSString>`.
JSArray<JSString> toJsStringArray(List<String> values) =>
    values.map((s) => s.toJS).toList(growable: false).toJS;

/// Reads MSAL's structured error properties (`errorCode`, `errorMessage`,
/// `subError`, `message`) from a JS rejection value using
/// `dart:js_interop_unsafe`.
MsalWebException extractMsalException(JSAny? reason) {
  if (reason != null && reason.isA<JSObject>()) {
    final obj = reason as JSObject;
    final errorCode = _readStringProperty(obj, 'errorCode') ??
        _readStringProperty(obj, 'name') ??
        'unknown_error';
    final errorMessage = _readStringProperty(obj, 'errorMessage') ??
        _readStringProperty(obj, 'message') ??
        'An unknown MSAL error occurred.';
    final subError = _readStringProperty(obj, 'subError');

    return mapMsalErrorCode(
      errorCode: errorCode,
      message: errorMessage,
      subError: subError,
    );
  }

  if (reason != null && reason.isA<JSString>()) {
    return MsalWebException(
      errorCode: 'unknown_error',
      message: (reason as JSString).toDart,
    );
  }

  return const MsalWebException(
    errorCode: 'unknown_error',
    message: 'An unknown MSAL error occurred.',
  );
}

String? _readStringProperty(JSObject obj, String property) {
  final value = obj.getProperty<JSAny?>(property.toJS);
  if (value == null || !value.isA<JSString>()) {
    return null;
  }
  final text = (value as JSString).toDart;
  return text.isEmpty ? null : text;
}
