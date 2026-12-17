import 'package:flutter_test/flutter_test.dart';
import 'package:msal_web/msal_web.dart';
import 'package:msal_web_example/main.dart';

void main() {
  testWidgets('renders sign-in actions safely on non-web VM', (tester) async {
    final msal = MsalWeb(MsalWebConfig(clientId: 'YOUR_CLIENT_ID'));
    await tester.pumpWidget(MsalExampleApp(msal: msal));

    expect(find.text('msal_web Example'), findsOneWidget);
    expect(find.text('Sign in (Popup)'), findsOneWidget);
    expect(find.text('Sign in (Redirect)'), findsOneWidget);
  });
}
