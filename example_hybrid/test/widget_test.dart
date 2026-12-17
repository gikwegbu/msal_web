import 'package:flutter_test/flutter_test.dart';
import 'package:msal_web_hybrid_example/main.dart';
import 'package:msal_web_hybrid_example/sso_service.dart';

void main() {
  testWidgets('renders hybrid SSO controls', (tester) async {
    final sso = SsoService(
      clientId: 'YOUR_CLIENT_ID',
      authority: 'https://login.microsoftonline.com/common',
      androidRedirectUri:
          'msauth://com.example.msal_web_hybrid_example/YOUR_SIGNATURE_HASH',
    );
    await tester.pumpWidget(HybridSsoApp(ssoService: sso));

    expect(find.text('Hybrid SSO Example'), findsOneWidget);
    expect(find.text('Sign in'), findsOneWidget);
  });
}
