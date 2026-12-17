import 'dart:async';
import 'dart:js_interop';

import 'exceptions.dart';
import 'interop/msal_js.dart';

@JS('window')
external _JsWindow get _window;

@JS('document')
external _JsDocument get _document;

extension type _JsWindow._(JSObject _) implements JSObject {
  external _JsLocation get location;
}

extension type _JsLocation._(JSObject _) implements JSObject {
  external String get origin;
}

extension type _JsDocument._(JSObject _) implements JSObject {
  external _JsElement? get head;
  external _JsElement? get body;
  external String get baseURI;
  external _JsScriptElement createElement(String tagName);
  external _JsScriptElement? querySelector(String selectors);
}

extension type _JsElement._(JSObject _) implements JSObject {
  external void appendChild(_JsScriptElement child);
}

extension type _JsScriptElement._(JSObject _) implements JSObject {
  external String get src;
  external set src(String value);
  external set async(bool value);
  external set type(String value);
  external void setAttribute(String name, String value);
  external void addEventListener(String type, JSFunction listener);
}

/// Returns `window.location.origin` in the current browser context.
String getWindowOrigin() => _window.location.origin;

/// Resolves [scriptUrl] relative to `document.baseURI` when it is not already
/// an absolute `http://` or `https://` URL.
String resolveScriptUrl(String scriptUrl) {
  final uri = Uri.tryParse(scriptUrl);
  if (uri != null && uri.hasScheme) {
    return scriptUrl;
  }
  final base = Uri.tryParse(_document.baseURI);
  if (base != null && base.hasScheme) {
    return base.resolve(scriptUrl).toString();
  }
  return scriptUrl;
}

final Map<String, Future<void>> _inFlightLoads = <String, Future<void>>{};

/// Ensures `globalThis.msal` is available, injecting a `<script>` tag for
/// [scriptUrl] if [loadMsalScript] is `true` and MSAL.js is not already loaded.
///
/// Concurrent calls for the same resolved URL share a single in-flight [Future].
Future<void> ensureMsalScriptLoaded({
  required String scriptUrl,
  required bool loadMsalScript,
}) {
  if (getMsalNamespace() != null) {
    return Future<void>.value();
  }

  if (!loadMsalScript) {
    return Future<void>.error(
      const MsalWebException(
        errorCode: 'msal_not_loaded',
        message: 'globalThis.msal is undefined and loadMsalScript is false. '
            'Include @azure/msal-browser in web/index.html or enable '
            'loadMsalScript.',
      ),
    );
  }

  final resolvedUrl = resolveScriptUrl(scriptUrl);
  final existingFuture = _inFlightLoads[resolvedUrl];
  if (existingFuture != null) {
    return existingFuture;
  }

  final future = _injectScript(resolvedUrl).whenComplete(() {
    _inFlightLoads.remove(resolvedUrl);
  });
  _inFlightLoads[resolvedUrl] = future;
  return future;
}

Future<void> _injectScript(String resolvedUrl) {
  final completer = Completer<void>();

  final existingTag = _document.querySelector(
    'script[data-msal-web-script="true"]',
  );
  if (existingTag != null && existingTag.src == resolvedUrl) {
    if (getMsalNamespace() != null) {
      return Future<void>.value();
    }
    _attachScriptListeners(existingTag, resolvedUrl, completer);
    return completer.future;
  }

  final script = _document.createElement('script')
    ..type = 'text/javascript'
    ..async = true
    ..src = resolvedUrl;
  script.setAttribute('data-msal-web-script', 'true');

  _attachScriptListeners(script, resolvedUrl, completer);

  final target = _document.head ?? _document.body;
  if (target == null) {
    return Future<void>.error(
      const MsalWebException(
        errorCode: 'script_load_error',
        message: 'Unable to inject MSAL.js: document.head and document.body '
            'are unavailable.',
      ),
    );
  }

  target.appendChild(script);
  return completer.future;
}

void _attachScriptListeners(
  _JsScriptElement script,
  String resolvedUrl,
  Completer<void> completer,
) {
  script.addEventListener(
    'load',
    ((JSAny? _) {
      if (completer.isCompleted) return;
      if (getMsalNamespace() == null) {
        completer.completeError(
          MsalWebException(
            errorCode: 'script_load_error',
            message:
                'Loaded $resolvedUrl, but globalThis.msal is still undefined.',
          ),
        );
        return;
      }
      completer.complete();
    }).toJS,
  );

  script.addEventListener(
    'error',
    ((JSAny? _) {
      if (completer.isCompleted) return;
      completer.completeError(
        MsalWebException(
          errorCode: 'script_load_error',
          message: 'Failed to load MSAL.js script from $resolvedUrl. Check '
              'asset bundling and Content-Security-Policy script-src rules.',
        ),
      );
    }).toJS,
  );
}
