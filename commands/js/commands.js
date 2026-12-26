/* Ribbon command handlers (function file). */
(function () {
  "use strict";

  Office.onReady(function () {
    // Actions defined in the manifest (ShowTaskpane) need no extra code.
    // Handlers for ExecuteFunction-style commands would be registered here.
    if (Office.actions && Office.actions.associate) {
      Office.actions.associate("noop", function (event) {
        event.completed();
      });
    }
  });
})();
