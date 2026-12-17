@TestOn('vm')
library;

import 'package:flutter_test/flutter_test.dart';
import 'package:msal_web/msal_web.dart';

void main() {
  group('mapMsalErrorCode', () {
    test('maps user_cancelled to MsalUserCancelledException', () {
      final ex = mapMsalErrorCode(
        errorCode: 'user_cancelled',
        message: 'User cancelled the flow.',
      );

      expect(ex, isA<MsalUserCancelledException>());
      expect(ex.errorCode, 'user_cancelled');
      expect(ex.message, 'User cancelled the flow.');
    });

    test(
      'maps interaction-required codes to MsalInteractionRequiredException',
      () {
        const codes = <String>[
          'interaction_required',
          'login_required',
          'consent_required',
          'no_account_error',
          'monitor_window_timeout',
          'timed_out',
        ];

        for (final code in codes) {
          final ex = mapMsalErrorCode(
            errorCode: code,
            message: 'Silent flow failed: $code',
          );
          expect(
            ex,
            isA<MsalInteractionRequiredException>(),
            reason: 'Expected $code to map to MsalInteractionRequiredException',
          );
          expect(ex.errorCode, code);
        }
      },
    );

    test(
      'maps interaction-required subError to MsalInteractionRequiredException',
      () {
        final ex = mapMsalErrorCode(
          errorCode: 'server_error',
          subError: 'consent_required',
          message: 'Admin or user consent is required.',
        );

        expect(ex, isA<MsalInteractionRequiredException>());
        expect(ex.subError, 'consent_required');
        expect(ex.toString(), contains('consent_required'));
      },
    );

    test('maps popup blocked codes to MsalPopupBlockedException', () {
      for (final code in const <String>[
        'popup_window_error',
        'empty_window_error',
      ]) {
        final ex = mapMsalErrorCode(
          errorCode: code,
          message: 'Popup could not open.',
        );
        expect(ex, isA<MsalPopupBlockedException>());
        expect(ex.errorCode, code);
      }
    });

    test(
      'maps interaction_in_progress to MsalInteractionInProgressException',
      () {
        final ex = mapMsalErrorCode(
          errorCode: 'interaction_in_progress',
          message: 'Interaction is currently in progress.',
        );

        expect(ex, isA<MsalInteractionInProgressException>());
      },
    );

    test('maps unrecognised codes to base MsalWebException', () {
      final ex = mapMsalErrorCode(
        errorCode: 'endpoints_resolution_error',
        message: 'Could not resolve authority endpoints.',
      );

      expect(ex, isA<MsalWebException>());
      expect(ex, isNot(isA<MsalUserCancelledException>()));
      expect(ex, isNot(isA<MsalInteractionRequiredException>()));
      expect(ex, isNot(isA<MsalPopupBlockedException>()));
      expect(ex, isNot(isA<MsalInteractionInProgressException>()));
      expect(
        ex.toString(),
        'MsalWebException(endpoints_resolution_error): '
        'Could not resolve authority endpoints.',
      );
    });

    test('normalises casing and surrounding whitespace on error codes', () {
      final ex = mapMsalErrorCode(
        errorCode: '  USER_CANCELLED  ',
        message: 'Cancelled',
      );

      expect(ex, isA<MsalUserCancelledException>());
    });
  });
}
