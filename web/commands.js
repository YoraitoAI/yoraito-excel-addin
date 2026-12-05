/* The ribbon button uses ShowTaskpane, so the commands page only needs to initialize Office. */
(function () {
  "use strict";
  if (window.Office && typeof Office.onReady === "function") {
    Office.onReady(function () { /* ready */ });
  }
})();
