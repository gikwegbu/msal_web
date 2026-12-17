import 'package:flutter/material.dart';

import 'sso_service.dart';

const String _clientId = String.fromEnvironment(
  'CLIENT_ID',
  defaultValue: 'YOUR_CLIENT_ID',
);
const String _authority = String.fromEnvironment(
  'AUTHORITY',
  defaultValue: 'https://login.microsoftonline.com/common',
);
const String _androidRedirectUri = String.fromEnvironment(
  'ANDROID_REDIRECT_URI',
  defaultValue:
      'msauth://com.example.msal_web_hybrid_example/YOUR_SIGNATURE_HASH',
);

void main() {
  WidgetsFlutterBinding.ensureInitialized();
  runApp(
    HybridSsoApp(
      ssoService: SsoService(
        clientId: _clientId,
        authority: _authority,
        androidRedirectUri: _androidRedirectUri,
      ),
    ),
  );
}

class HybridSsoApp extends StatelessWidget {
  const HybridSsoApp({super.key, required this.ssoService});

  final SsoService ssoService;

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'msal_web + msal_auth Hybrid Example',
      theme: ThemeData(
        colorScheme: ColorScheme.fromSeed(seedColor: const Color(0xFF0078D4)),
        useMaterial3: true,
      ),
      home: HybridHomePage(ssoService: ssoService),
    );
  }
}

class HybridHomePage extends StatefulWidget {
  const HybridHomePage({super.key, required this.ssoService});

  final SsoService ssoService;

  @override
  State<HybridHomePage> createState() => _HybridHomePageState();
}

class _HybridHomePageState extends State<HybridHomePage> {
  SsoUser? _user;
  String _status = 'Not initialised';
  bool _busy = false;
  bool _initialised = false;

  Future<void> _ensureInitialised() async {
    if (_initialised) return;
    await widget.ssoService.initialise();
    _initialised = true;
  }

  Future<void> _signIn() async {
    setState(() => _busy = true);
    try {
      await _ensureInitialised();
      final user = await widget.ssoService.signIn();
      setState(() {
        _user = user;
        _status = 'Signed in as ${user.username}.';
      });
    } on SsoCancelledException {
      setState(() => _status = 'Sign-in cancelled.');
    } on SsoException catch (e) {
      setState(() => _status = 'SSO error: ${e.message}');
    } finally {
      if (mounted) setState(() => _busy = false);
    }
  }

  Future<void> _signInSilent() async {
    setState(() => _busy = true);
    try {
      await _ensureInitialised();
      final user = await widget.ssoService.signInSilent();
      setState(() {
        _user = user;
        _status = user != null
            ? 'Silent sign-in succeeded for ${user.username}.'
            : 'No cached session; interactive sign-in required.';
      });
    } on SsoException catch (e) {
      setState(() => _status = 'SSO error: ${e.message}');
    } finally {
      if (mounted) setState(() => _busy = false);
    }
  }

  Future<void> _signOut() async {
    setState(() => _busy = true);
    try {
      await _ensureInitialised();
      await widget.ssoService.signOut();
      setState(() {
        _user = null;
        _status = 'Signed out.';
      });
    } on SsoException catch (e) {
      setState(() => _status = 'SSO error: ${e.message}');
    } finally {
      if (mounted) setState(() => _busy = false);
    }
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('Hybrid SSO Example')),
      body: Padding(
        padding: const EdgeInsets.all(24),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: <Widget>[
            Text('Status: $_status'),
            const SizedBox(height: 12),
            if (_user != null) ...<Widget>[
              Text('Username: ${_user!.username}'),
              Text('Tenant ID: ${_user!.tenantId}'),
              Text('OID: ${_user!.oid}'),
              const SizedBox(height: 12),
            ],
            Wrap(
              spacing: 12,
              runSpacing: 12,
              children: <Widget>[
                FilledButton(
                  onPressed: _busy ? null : _signIn,
                  child: const Text('Sign in'),
                ),
                OutlinedButton(
                  onPressed: _busy ? null : _signInSilent,
                  child: const Text('Sign in silently'),
                ),
                OutlinedButton(
                  onPressed: _busy ? null : _signOut,
                  child: const Text('Sign out'),
                ),
              ],
            ),
          ],
        ),
      ),
    );
  }
}
