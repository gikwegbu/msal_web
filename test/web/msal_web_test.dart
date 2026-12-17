@TestOn('browser')
library;

import 'dart:js_interop';
import 'dart:js_interop_unsafe';

import 'package:flutter_test/flutter_test.dart';
import 'package:msal_web/msal_web.dart';

@JS('eval')
external JSAny? _jsEval(String code);

void _installFakeMsal() {
  _jsEval('''
    (function() {
      const state = {
        initCount: 0,
        lastConfig: null,
        lastLoginPopupRequest: null,
        lastLoginRedirectRequest: null,
        lastSilentRequest: null,
        lastAcquirePopupRequest: null,
        lastClearCacheRequest: null,
        lastLogoutPopupRequest: null,
        lastLogoutRedirectRequest: null,
        redirectResult: null,
        failNextInitWith: null,
        failNextLoginPopupWith: null,
        failNextSilentWith: null,
        accounts: [],
        activeAccount: null,
      };

      function makeAuthResult(scopes, account) {
        return {
          idToken: 'fake-id-token',
          accessToken: 'fake-access-token',
          scopes: scopes || ['openid', 'profile', 'email'],
          expiresOn: new Date(Date.UTC(2030, 0, 1, 12, 0, 0)),
          account: account || {
            username: 'alex@example.com',
            name: 'Alex Example',
            homeAccountId: 'uid.tid',
            localAccountId: 'oid-123',
            tenantId: 'tid-456',
            environment: 'login.microsoftonline.com',
          },
        };
      }

      class FakePublicClientApplication {
        constructor(config) {
          state.lastConfig = config;
        }

        async initialize() {
          state.initCount += 1;
          await new Promise((resolve) => setTimeout(resolve, 10));
          if (state.failNextInitWith) {
            const err = state.failNextInitWith;
            state.failNextInitWith = null;
            throw err;
          }
        }

        async handleRedirectPromise() {
          return state.redirectResult;
        }

        async loginPopup(request) {
          state.lastLoginPopupRequest = request;
          if (state.failNextLoginPopupWith) {
            const err = state.failNextLoginPopupWith;
            state.failNextLoginPopupWith = null;
            throw err;
          }
          const result = makeAuthResult(request && request.scopes);
          state.accounts = [result.account];
          return result;
        }

        async loginRedirect(request) {
          state.lastLoginRedirectRequest = request;
        }

        async acquireTokenSilent(request) {
          state.lastSilentRequest = request;
          if (state.failNextSilentWith) {
            const err = state.failNextSilentWith;
            state.failNextSilentWith = null;
            throw err;
          }
          return makeAuthResult(request.scopes, request.account);
        }

        async acquireTokenPopup(request) {
          state.lastAcquirePopupRequest = request;
          const result = makeAuthResult(request.scopes, request.account);
          state.accounts = [result.account];
          return result;
        }

        getAllAccounts() {
          return state.accounts.slice();
        }

        getAccount(filter) {
          return state.accounts.find(
            (a) => a.homeAccountId === filter.homeAccountId
          ) || null;
        }

        getActiveAccount() {
          return state.activeAccount;
        }

        setActiveAccount(account) {
          state.activeAccount = account;
        }

        async clearCache(request) {
          state.lastClearCacheRequest = request || null;
          state.accounts = [];
        }

        async logoutPopup(request) {
          state.lastLogoutPopupRequest = request || null;
          state.accounts = [];
        }

        async logoutRedirect(request) {
          state.lastLogoutRedirectRequest = request || null;
          state.accounts = [];
        }
      }

      globalThis.__fakeMsalState = state;
      globalThis.msal = {
        PublicClientApplication: FakePublicClientApplication,
      };
    })();
  ''');
}

void _clearFakeMsal() {
  _jsEval('''
    delete globalThis.msal;
    delete globalThis.__fakeMsalState;
  ''');
}

JSObject get _fakeState =>
    globalContext.getProperty<JSAny?>('__fakeMsalState'.toJS)! as JSObject;

void main() {
  setUp(_installFakeMsal);
  tearDown(_clearFakeMsal);

  test('reports isSupported as true on web', () {
    expect(MsalWeb.isSupported, isTrue);
  });

  test('initialize is idempotent and shares one in-flight Future', () async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));

    await Future.wait<void>(<Future<void>>[
      msal.initialize(),
      msal.initialize(),
      msal.initialize(),
    ]);
    await msal.initialize();

    final initCount =
        (_fakeState.getProperty<JSAny?>('initCount'.toJS)! as JSNumber)
            .toDartInt;
    expect(initCount, 1);

    final lastConfig =
        _fakeState.getProperty<JSAny?>('lastConfig'.toJS)! as JSObject;
    final auth = lastConfig.getProperty<JSAny?>('auth'.toJS)! as JSObject;
    final cache = lastConfig.getProperty<JSAny?>('cache'.toJS)! as JSObject;

    expect(
      (auth.getProperty<JSAny?>('clientId'.toJS)! as JSString).toDart,
      'YOUR_CLIENT_ID',
    );
    expect(
      (auth.getProperty<JSAny?>('redirectUri'.toJS)! as JSString).toDart,
      endsWith('/redirect.html'),
    );
    expect(
      (cache.getProperty<JSAny?>('cacheLocation'.toJS)! as JSString).toDart,
      'sessionStorage',
    );
  });

  test(
      'fails with msal_not_loaded when loadMsalScript is false and msal is '
      'missing', () async {
    _clearFakeMsal();
    final msal = MsalWeb(
      MsalWebConfig(
        clientId: 'YOUR_CLIENT_ID',
        loadMsalScript: false,
      ),
    );

    await expectLater(
      msal.initialize(),
      throwsA(
        isA<MsalWebException>().having(
          (MsalWebException e) => e.errorCode,
          'errorCode',
          'msal_not_loaded',
        ),
      ),
    );
  });

  test(
      'captures redirect result during initialize and returns it from '
      'handleRedirectResult', () async {
    _jsEval('''
      globalThis.__fakeMsalState.redirectResult = {
        idToken: 'redirect-id-token',
        accessToken: 'redirect-access-token',
        scopes: ['openid', 'profile'],
        expiresOn: new Date(Date.UTC(2030, 5, 15, 0, 0, 0)),
        account: {
          username: 'sam@example.com',
          name: 'Sam Redirect',
          homeAccountId: 'sam.tid',
          localAccountId: 'sam-oid',
          tenantId: 'sam-tid',
          environment: 'login.microsoftonline.com',
        },
      };
    ''');

    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await msal.initialize();

    final result = await msal.handleRedirectResult();
    expect(result, isNotNull);
    expect(result!.idToken, 'redirect-id-token');
    expect(result.accessToken, 'redirect-access-token');
    expect(result.account.username, 'sam@example.com');
    expect(result.account.tenantId, 'sam-tid');
    expect(result.expiresOn, DateTime.utc(2030, 6, 15));
    expect(msal.activeAccount?.username, 'sam@example.com');
  });

  test('loginPopup maps scopes, prompt, loginHint, and result', () async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await msal.initialize();

    final result = await msal.loginPopup(
      scopes: const <String>['openid', 'User.Read'],
      prompt: MsalPrompt.selectAccount,
      loginHint: 'alex@example.com',
    );

    expect(result.idToken, 'fake-id-token');
    expect(result.accessToken, 'fake-access-token');
    expect(result.scopes, const <String>['openid', 'User.Read']);
    expect(result.expiresOn, DateTime.utc(2030, 1, 1, 12));
    expect(result.account.username, 'alex@example.com');
    expect(result.account.localAccountId, 'oid-123');
    expect(result.account.tenantId, 'tid-456');
    expect(msal.getAllAccounts(), hasLength(1));
    expect(msal.activeAccount, equals(result.account));

    final jsReq = _fakeState.getProperty<JSAny?>('lastLoginPopupRequest'.toJS)!
        as JSObject;
    expect(
      (jsReq.getProperty<JSAny?>('prompt'.toJS)! as JSString).toDart,
      'select_account',
    );
    expect(
      (jsReq.getProperty<JSAny?>('loginHint'.toJS)! as JSString).toDart,
      'alex@example.com',
    );
  });

  test('loginRedirect forwards request parameters', () async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await msal.initialize();

    await msal.loginRedirect(
      scopes: const <String>['openid', 'profile'],
      prompt: MsalPrompt.login,
      loginHint: 'alex@example.com',
    );

    final jsReq = _fakeState
        .getProperty<JSAny?>('lastLoginRedirectRequest'.toJS)! as JSObject;
    expect(
      (jsReq.getProperty<JSAny?>('prompt'.toJS)! as JSString).toDart,
      'login',
    );
    expect(
      (jsReq.getProperty<JSAny?>('loginHint'.toJS)! as JSString).toDart,
      'alex@example.com',
    );
  });

  test(
      'acquireTokenSilent throws MsalInteractionRequiredException when no '
      'account is cached', () async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await msal.initialize();

    await expectLater(
      msal.acquireTokenSilent(scopes: const <String>['User.Read']),
      throwsA(
        isA<MsalInteractionRequiredException>().having(
          (MsalInteractionRequiredException e) => e.errorCode,
          'errorCode',
          'no_account_error',
        ),
      ),
    );
  });

  test('acquireTokenSilent and acquireTokenPopup work with cached account',
      () async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await msal.initialize();

    final login = await msal.loginPopup();
    final silent = await msal.acquireTokenSilent(
      scopes: const <String>['User.Read'],
      forceRefresh: true,
    );
    expect(silent.account, equals(login.account));

    final jsSilentReq =
        _fakeState.getProperty<JSAny?>('lastSilentRequest'.toJS)! as JSObject;
    expect(
      (jsSilentReq.getProperty<JSAny?>('forceRefresh'.toJS)! as JSBoolean)
          .toDart,
      isTrue,
    );

    final popup = await msal.acquireTokenPopup(
      scopes: const <String>['Mail.Read'],
      account: login.account,
    );
    expect(popup.scopes, const <String>['Mail.Read']);
  });

  test('maps JS MSAL error properties to typed Dart exceptions', () async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await msal.initialize();

    _jsEval('''
      globalThis.__fakeMsalState.failNextLoginPopupWith = {
        errorCode: 'user_cancelled',
        errorMessage: 'User cancelled the flow.',
      };
    ''');
    await expectLater(
      msal.loginPopup(),
      throwsA(isA<MsalUserCancelledException>()),
    );

    _jsEval('''
      globalThis.__fakeMsalState.failNextLoginPopupWith = {
        errorCode: 'popup_window_error',
        errorMessage: 'Browser blocked the popup.',
      };
    ''');
    await expectLater(
      msal.loginPopup(),
      throwsA(isA<MsalPopupBlockedException>()),
    );

    _jsEval('''
      globalThis.__fakeMsalState.failNextLoginPopupWith = {
        errorCode: 'interaction_in_progress',
        errorMessage: 'Interaction is currently in progress.',
      };
    ''');
    await expectLater(
      msal.loginPopup(),
      throwsA(isA<MsalInteractionInProgressException>()),
    );

    await msal.loginPopup();

    _jsEval('''
      globalThis.__fakeMsalState.failNextSilentWith = {
        errorCode: 'interaction_required',
        errorMessage: 'MFA required.',
        subError: 'consent_required',
      };
    ''');
    await expectLater(
      msal.acquireTokenSilent(scopes: const <String>['User.Read']),
      throwsA(
        isA<MsalInteractionRequiredException>().having(
          (MsalInteractionRequiredException e) => e.subError,
          'subError',
          'consent_required',
        ),
      ),
    );
  });

  test('logout supports local, popup, and redirect modes', () async {
    final msal = MsalWeb(
      MsalWebConfig(
        clientId: 'YOUR_CLIENT_ID',
        postLogoutRedirectUri: 'https://app.example.com/signed-out',
      ),
    );
    await msal.initialize();

    await msal.loginPopup();
    expect(msal.activeAccount, isNotNull);

    await msal.logout(mode: MsalLogoutMode.local);
    expect(msal.activeAccount, isNull);
    expect(msal.getAllAccounts(), isEmpty);
    expect(
      _fakeState.getProperty<JSAny?>('lastClearCacheRequest'.toJS),
      isNotNull,
    );

    await msal.loginPopup();
    await msal.logout(mode: MsalLogoutMode.popup);
    expect(msal.activeAccount, isNull);
    final popupReq = _fakeState
        .getProperty<JSAny?>('lastLogoutPopupRequest'.toJS)! as JSObject;
    expect(
      (popupReq.getProperty<JSAny?>('postLogoutRedirectUri'.toJS)! as JSString)
          .toDart,
      'https://app.example.com/signed-out',
    );

    await msal.loginPopup();
    await msal.logout(mode: MsalLogoutMode.redirect);
    final redirectReq = _fakeState
        .getProperty<JSAny?>('lastLogoutRedirectRequest'.toJS)! as JSObject;
    expect(
      (redirectReq.getProperty<JSAny?>('postLogoutRedirectUri'.toJS)!
              as JSString)
          .toDart,
      'https://app.example.com/signed-out',
    );
  });
}
