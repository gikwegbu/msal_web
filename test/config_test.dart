@TestOn('vm')
library;

import 'package:flutter_test/flutter_test.dart';
import 'package:msal_web/msal_web.dart';

void main() {
  group('MsalWebConfig', () {
    test('uses secure defaults', () {
      final config = MsalWebConfig(clientId: 'YOUR_CLIENT_ID');

      expect(config.clientId, 'YOUR_CLIENT_ID');
      expect(config.authority, 'https://login.microsoftonline.com/common');
      expect(config.redirectUri, isNull);
      expect(config.postLogoutRedirectUri, isNull);
      expect(config.cacheLocation, MsalCacheLocation.sessionStorage);
      expect(
        config.msalScriptUrl,
        'assets/packages/msal_web/assets/msal-browser.min.js',
      );
      expect(config.loadMsalScript, isTrue);
      expect(config.knownAuthorities, isEmpty);
      expect(config.singleAccountMode, isTrue);
    });

    test('accepts valid custom configuration', () {
      final config = MsalWebConfig(
        clientId: 'YOUR_CLIENT_ID',
        authority: 'https://login.microsoftonline.com/YOUR_TENANT_ID',
        redirectUri: 'http://localhost:5000/redirect.html',
        postLogoutRedirectUri: 'http://localhost:5000',
        cacheLocation: MsalCacheLocation.memoryStorage,
        msalScriptUrl: 'https://cdn.example.com/msal-browser.min.js',
        loadMsalScript: false,
        knownAuthorities: const <String>['contoso.b2clogin.com'],
        singleAccountMode: false,
      );

      expect(
        config.authority,
        'https://login.microsoftonline.com/YOUR_TENANT_ID',
      );
      expect(config.redirectUri, 'http://localhost:5000/redirect.html');
      expect(config.postLogoutRedirectUri, 'http://localhost:5000');
      expect(config.cacheLocation, MsalCacheLocation.memoryStorage);
      expect(config.loadMsalScript, isFalse);
      expect(config.knownAuthorities, const <String>['contoso.b2clogin.com']);
      expect(config.singleAccountMode, isFalse);
    });

    test('rejects empty or whitespace clientId', () {
      expect(() => MsalWebConfig(clientId: ''), throwsArgumentError);
      expect(() => MsalWebConfig(clientId: '   '), throwsArgumentError);
    });

    test('rejects non-HTTPS authority', () {
      expect(
        () => MsalWebConfig(
          clientId: 'YOUR_CLIENT_ID',
          authority: 'http://login.microsoftonline.com/common',
        ),
        throwsArgumentError,
      );
      expect(
        () => MsalWebConfig(
          clientId: 'YOUR_CLIENT_ID',
          authority: 'not-a-uri',
        ),
        throwsArgumentError,
      );
    });

    test('rejects invalid redirectUri and postLogoutRedirectUri', () {
      expect(
        () => MsalWebConfig(
          clientId: 'YOUR_CLIENT_ID',
          redirectUri: 'msauth://com.example.app/hash',
        ),
        throwsArgumentError,
      );
      expect(
        () => MsalWebConfig(
          clientId: 'YOUR_CLIENT_ID',
          postLogoutRedirectUri: '/relative/path',
        ),
        throwsArgumentError,
      );
    });

    test('rejects empty msalScriptUrl when loadMsalScript is true', () {
      expect(
        () => MsalWebConfig(
          clientId: 'YOUR_CLIENT_ID',
          msalScriptUrl: '',
        ),
        throwsArgumentError,
      );
      expect(
        () => MsalWebConfig(
          clientId: 'YOUR_CLIENT_ID',
          msalScriptUrl: '',
          loadMsalScript: false,
        ),
        returnsNormally,
      );
    });
  });

  group('Models', () {
    test('enum JS values match MSAL.js specification', () {
      expect(MsalCacheLocation.sessionStorage.jsValue, 'sessionStorage');
      expect(MsalCacheLocation.localStorage.jsValue, 'localStorage');
      expect(MsalCacheLocation.memoryStorage.jsValue, 'memoryStorage');

      expect(MsalPrompt.login.jsValue, 'login');
      expect(MsalPrompt.selectAccount.jsValue, 'select_account');
      expect(MsalPrompt.consent.jsValue, 'consent');
      expect(MsalPrompt.none.jsValue, 'none');
    });

    test('MsalAuthResult.toString never includes tokens', () {
      const account = MsalAccount(
        username: 'alex@example.com',
        name: 'Alex Example',
        homeAccountId: 'home-1',
        localAccountId: 'oid-1',
        tenantId: 'tid-1',
        environment: 'login.microsoftonline.com',
      );
      const result = MsalAuthResult(
        idToken: 'SECRET_ID_TOKEN_VALUE',
        accessToken: 'SECRET_ACCESS_TOKEN_VALUE',
        scopes: <String>['openid', 'profile'],
        account: account,
      );

      final text = result.toString();
      expect(text, isNot(contains('SECRET_ID_TOKEN_VALUE')));
      expect(text, isNot(contains('SECRET_ACCESS_TOKEN_VALUE')));
      expect(text, contains('alex@example.com'));
    });

    test('MsalAccount equality compares all fields', () {
      const a = MsalAccount(
        username: 'alex@example.com',
        name: 'Alex',
        homeAccountId: 'home-1',
        localAccountId: 'oid-1',
        tenantId: 'tid-1',
        environment: 'login.microsoftonline.com',
      );
      const b = MsalAccount(
        username: 'alex@example.com',
        name: 'Alex',
        homeAccountId: 'home-1',
        localAccountId: 'oid-1',
        tenantId: 'tid-1',
        environment: 'login.microsoftonline.com',
      );
      expect(a, equals(b));
      expect(a.hashCode, equals(b.hashCode));
    });
  });

  group('MsalWeb non-web stub', () {
    test('reports isSupported as false and throws UnsupportedError', () {
      expect(MsalWeb.isSupported, isFalse);

      final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));

      expect(msal.initialize, throwsUnsupportedError);
      expect(msal.handleRedirectResult, throwsUnsupportedError);
      expect(msal.loginPopup, throwsUnsupportedError);
      expect(msal.loginRedirect, throwsUnsupportedError);
      expect(
        () => msal.acquireTokenSilent(scopes: const <String>['User.Read']),
        throwsUnsupportedError,
      );
      expect(
        () => msal.acquireTokenPopup(scopes: const <String>['User.Read']),
        throwsUnsupportedError,
      );
      expect(msal.getAllAccounts, throwsUnsupportedError);
      expect(() => msal.activeAccount, throwsUnsupportedError);
      expect(() => msal.setActiveAccount(null), throwsUnsupportedError);
      expect(msal.logout, throwsUnsupportedError);
    });
  });
}
