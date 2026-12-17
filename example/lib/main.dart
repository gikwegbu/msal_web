import 'package:flutter/material.dart';
import 'package:msal_web/msal_web.dart';

const String _clientId = String.fromEnvironment(
  'CLIENT_ID',
  defaultValue: 'YOUR_CLIENT_ID',
);
const String _authority = String.fromEnvironment(
  'AUTHORITY',
  defaultValue: MsalWebConfig.defaultAuthority,
);
const String _apiScope = String.fromEnvironment(
  'API_SCOPE',
  defaultValue: 'User.Read',
);

Future<void> main() async {
  WidgetsFlutterBinding.ensureInitialized();

  final msal = MsalWeb(
    MsalWebConfig(clientId: _clientId, authority: _authority),
  );

  MsalAuthResult? initialRedirectResult;
  String? startupError;

  if (MsalWeb.isSupported) {
    try {
      await msal.initialize();
      initialRedirectResult = await msal.handleRedirectResult();
    } on MsalWebException catch (e) {
      startupError = '${e.errorCode}: ${e.message}';
    }
  }

  runApp(
    MsalExampleApp(
      msal: msal,
      initialRedirectResult: initialRedirectResult,
      startupError: startupError,
    ),
  );
}

class MsalExampleApp extends StatelessWidget {
  const MsalExampleApp({
    super.key,
    required this.msal,
    this.initialRedirectResult,
    this.startupError,
  });

  final MsalWeb msal;
  final MsalAuthResult? initialRedirectResult;
  final String? startupError;

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'msal_web Example',
      theme: ThemeData(
        colorScheme: ColorScheme.fromSeed(seedColor: const Color(0xFF0078D4)),
        useMaterial3: true,
      ),
      home: MsalHomePage(
        msal: msal,
        initialRedirectResult: initialRedirectResult,
        startupError: startupError,
      ),
    );
  }
}

class MsalHomePage extends StatefulWidget {
  const MsalHomePage({
    super.key,
    required this.msal,
    this.initialRedirectResult,
    this.startupError,
  });

  final MsalWeb msal;
  final MsalAuthResult? initialRedirectResult;
  final String? startupError;

  @override
  State<MsalHomePage> createState() => _MsalHomePageState();
}

class _MsalHomePageState extends State<MsalHomePage> {
  static const List<String> _loginScopes = <String>[
    'openid',
    'profile',
    'email',
  ];

  MsalAccount? _account;
  MsalAuthResult? _lastResult;
  String _status = 'Ready';
  bool _busy = false;

  @override
  void initState() {
    super.initState();
    if (widget.startupError != null) {
      _status = 'Initialisation failed: ${widget.startupError}';
      return;
    }
    if (widget.initialRedirectResult != null) {
      _lastResult = widget.initialRedirectResult;
      _account = widget.initialRedirectResult!.account;
      _status = 'Signed in via redirect.';
    } else if (MsalWeb.isSupported) {
      final existing = widget.msal.activeAccount ??
          (widget.msal.getAllAccounts().isNotEmpty
              ? widget.msal.getAllAccounts().first
              : null);
      if (existing != null) {
        widget.msal.setActiveAccount(existing);
        _account = existing;
        _status = 'Restored cached session.';
      }
    } else {
      _status = 'msal_web is only supported on Flutter web.';
    }
  }

  Future<void> _signInPopup() async {
    await _runAuthAction(() async {
      final result = await widget.msal.loginPopup(
        scopes: _loginScopes,
        prompt: MsalPrompt.selectAccount,
      );
      setState(() {
        _lastResult = result;
        _account = result.account;
        _status = 'Signed in via popup.';
      });
    });
  }

  Future<void> _signInRedirect() async {
    await _runAuthAction(() async {
      await widget.msal.loginRedirect(
        scopes: _loginScopes,
        prompt: MsalPrompt.selectAccount,
      );
    });
  }

  Future<void> _acquireTokenSilentThenPopup() async {
    await _runAuthAction(() async {
      final scopes = <String>[_apiScope];
      try {
        final result = await widget.msal.acquireTokenSilent(
          scopes: scopes,
          account: _account,
        );
        setState(() {
          _lastResult = result;
          _account = result.account;
          _status = 'Acquired token silently for $_apiScope.';
        });
      } on MsalInteractionRequiredException {
        final result = await widget.msal.acquireTokenPopup(
          scopes: scopes,
          account: _account,
        );
        setState(() {
          _lastResult = result;
          _account = result.account;
          _status = 'Interaction required; acquired token via popup.';
        });
      }
    });
  }

  Future<void> _signOut(MsalLogoutMode mode) async {
    await _runAuthAction(() async {
      await widget.msal.logout(mode: mode, account: _account);
      setState(() {
        _account = null;
        _lastResult = null;
        _status = 'Signed out (${mode.name}).';
      });
    });
  }

  Future<void> _runAuthAction(Future<void> Function() action) async {
    if (!MsalWeb.isSupported) {
      setState(() => _status = 'msal_web is only supported on Flutter web.');
      return;
    }
    setState(() => _busy = true);
    try {
      await action();
    } on MsalUserCancelledException {
      setState(() => _status = 'Sign-in was cancelled by the user.');
    } on MsalPopupBlockedException {
      setState(
        () => _status = 'Popup was blocked by the browser. Try redirect login.',
      );
    } on MsalInteractionInProgressException {
      setState(() => _status = 'Another sign-in flow is already in progress.');
    } on MsalInteractionRequiredException catch (e) {
      setState(() => _status = 'Interaction required (${e.errorCode}).');
    } on MsalWebException catch (e) {
      setState(() => _status = 'MSAL error (${e.errorCode}): ${e.message}');
    } finally {
      if (mounted) {
        setState(() => _busy = false);
      }
    }
  }

  @override
  Widget build(BuildContext context) {
    final isPlaceholder = _clientId == 'YOUR_CLIENT_ID';

    return Scaffold(
      appBar: AppBar(title: const Text('msal_web Example')),
      body: Center(
        child: ConstrainedBox(
          constraints: const BoxConstraints(maxWidth: 560),
          child: ListView(
            padding: const EdgeInsets.all(24),
            children: <Widget>[
              if (isPlaceholder)
                const Card(
                  color: Color(0xFFFFF4CE),
                  child: Padding(
                    padding: EdgeInsets.all(16),
                    child: Text(
                      'Pass your Microsoft Entra Client ID via '
                      '--dart-define=CLIENT_ID=<YOUR_CLIENT_ID> '
                      'before testing live sign-in.',
                    ),
                  ),
                ),
              const SizedBox(height: 12),
              Card(
                child: Padding(
                  padding: const EdgeInsets.all(16),
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.start,
                    children: <Widget>[
                      Text(
                        'Status',
                        style: Theme.of(context).textTheme.titleMedium,
                      ),
                      const SizedBox(height: 8),
                      Text(_status),
                      if (_busy) ...<Widget>[
                        const SizedBox(height: 12),
                        const LinearProgressIndicator(),
                      ],
                    ],
                  ),
                ),
              ),
              const SizedBox(height: 12),
              if (_account != null)
                Card(
                  child: Padding(
                    padding: const EdgeInsets.all(16),
                    child: Column(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: <Widget>[
                        Text(
                          'Signed-in account',
                          style: Theme.of(context).textTheme.titleMedium,
                        ),
                        const SizedBox(height: 8),
                        Text('Name: ${_account!.name ?? '(not provided)'}'),
                        Text('Username: ${_account!.username}'),
                        Text('Tenant ID (tid): ${_account!.tenantId}'),
                        Text('Object ID (oid): ${_account!.localAccountId}'),
                        if (_lastResult != null) ...<Widget>[
                          const Divider(height: 24),
                          Text(
                            'ID token present: '
                            '${_lastResult!.idToken.isNotEmpty}',
                          ),
                          Text(
                            'Access token present: '
                            '${_lastResult!.accessToken.isNotEmpty}',
                          ),
                          Text(
                            'Granted scopes: '
                            '${_lastResult!.scopes.join(', ')}',
                          ),
                          Text(
                            'Expires (UTC): '
                            '${_lastResult!.expiresOn?.toIso8601String() ?? 'n/a'}',
                          ),
                        ],
                      ],
                    ),
                  ),
                ),
              const SizedBox(height: 16),
              Wrap(
                spacing: 12,
                runSpacing: 12,
                children: <Widget>[
                  FilledButton(
                    onPressed: _busy ? null : _signInPopup,
                    child: const Text('Sign in (Popup)'),
                  ),
                  FilledButton.tonal(
                    onPressed: _busy ? null : _signInRedirect,
                    child: const Text('Sign in (Redirect)'),
                  ),
                  OutlinedButton(
                    onPressed: _busy ? null : _acquireTokenSilentThenPopup,
                    child: const Text('Acquire token silently'),
                  ),
                  OutlinedButton(
                    onPressed:
                        _busy ? null : () => _signOut(MsalLogoutMode.local),
                    child: const Text('Sign out (Local)'),
                  ),
                  OutlinedButton(
                    onPressed:
                        _busy ? null : () => _signOut(MsalLogoutMode.popup),
                    child: const Text('Sign out (Popup)'),
                  ),
                  OutlinedButton(
                    onPressed:
                        _busy ? null : () => _signOut(MsalLogoutMode.redirect),
                    child: const Text('Sign out (Redirect)'),
                  ),
                ],
              ),
            ],
          ),
        ),
      ),
    );
  }
}
