/// Base exception thrown for Microsoft Entra / MSAL.js errors on the web.
class MsalWebException implements Exception {
  /// Creates an [MsalWebException].
  const MsalWebException({
    required this.errorCode,
    required this.message,
    this.subError,
  });

  /// Machine-readable error code reported by MSAL.js or Microsoft Entra ID.
  final String errorCode;

  /// Human-readable error message from MSAL.js.
  final String message;

  /// Optional sub-error code reported by Microsoft Entra ID (for example,
  /// `consent_required` or `bad_token`).
  final String? subError;

  @override
  String toString() {
    final sub = subError != null && subError!.isNotEmpty ? ' [$subError]' : '';
    return '$runtimeType($errorCode$sub): $message';
  }
}

/// Thrown when the user closes or cancels the Microsoft sign-in flow.
///
/// Mapped from MSAL error code `user_cancelled`.
class MsalUserCancelledException extends MsalWebException {
  /// Creates an [MsalUserCancelledException].
  const MsalUserCancelledException({
    required super.errorCode,
    required super.message,
    super.subError,
  });
}

/// Thrown when silent token acquisition cannot complete without user
/// interaction.
///
/// Catch this exception around `acquireTokenSilent` and fall back to
/// `acquireTokenPopup` or `loginRedirect`.
///
/// Mapped from MSAL error codes `interaction_required`, `login_required`,
/// `consent_required`, `no_account_error`, `monitor_window_timeout`, and
/// `timed_out` (or matching `subError` values).
class MsalInteractionRequiredException extends MsalWebException {
  /// Creates an [MsalInteractionRequiredException].
  const MsalInteractionRequiredException({
    required super.errorCode,
    required super.message,
    super.subError,
  });
}

/// Thrown when the browser blocks or fails to open the MSAL popup window.
///
/// Mapped from MSAL error codes `popup_window_error` and `empty_window_error`.
class MsalPopupBlockedException extends MsalWebException {
  /// Creates an [MsalPopupBlockedException].
  const MsalPopupBlockedException({
    required super.errorCode,
    required super.message,
    super.subError,
  });
}

/// Thrown when another interactive MSAL flow is already in progress.
///
/// Mapped from MSAL error code `interaction_in_progress`.
class MsalInteractionInProgressException extends MsalWebException {
  /// Creates an [MsalInteractionInProgressException].
  const MsalInteractionInProgressException({
    required super.errorCode,
    required super.message,
    super.subError,
  });
}

const Set<String> _interactionRequiredCodes = <String>{
  'interaction_required',
  'login_required',
  'consent_required',
  'no_account_error',
  'monitor_window_timeout',
  'timed_out',
};

const Set<String> _popupBlockedCodes = <String>{
  'popup_window_error',
  'empty_window_error',
};

/// Maps an MSAL.js [errorCode] (and optional [subError]) to the most specific
/// typed [MsalWebException] subclass.
MsalWebException mapMsalErrorCode({
  required String errorCode,
  required String message,
  String? subError,
}) {
  final normalisedCode = errorCode.trim().toLowerCase();
  final normalisedSubError = subError?.trim().toLowerCase();

  if (normalisedCode == 'user_cancelled') {
    return MsalUserCancelledException(
      errorCode: errorCode,
      message: message,
      subError: subError,
    );
  }

  if (_interactionRequiredCodes.contains(normalisedCode) ||
      (normalisedSubError != null &&
          _interactionRequiredCodes.contains(normalisedSubError))) {
    return MsalInteractionRequiredException(
      errorCode: errorCode,
      message: message,
      subError: subError,
    );
  }

  if (_popupBlockedCodes.contains(normalisedCode)) {
    return MsalPopupBlockedException(
      errorCode: errorCode,
      message: message,
      subError: subError,
    );
  }

  if (normalisedCode == 'interaction_in_progress') {
    return MsalInteractionInProgressException(
      errorCode: errorCode,
      message: message,
      subError: subError,
    );
  }

  return MsalWebException(
    errorCode: errorCode,
    message: message,
    subError: subError,
  );
}
