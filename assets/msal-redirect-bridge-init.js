(function () {
  if (
    typeof window !== 'undefined' &&
    window.msalRedirectBridge &&
    typeof window.msalRedirectBridge.broadcastResponseToMainFrame === 'function'
  ) {
    window.msalRedirectBridge.broadcastResponseToMainFrame().catch(function () {
      // Errors (for example, direct navigation with no auth payload) are
      // intentionally swallowed so no tokens or stack details are exposed.
    });
  }
})();
