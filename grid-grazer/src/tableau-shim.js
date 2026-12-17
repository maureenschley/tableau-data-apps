// Stand-in for the Tableau Extensions API on the hosted (Tableau Public) build.
// It answers the three calls the app makes from data bundled with the page; nothing is fetched.
(function () {
  'use strict';
  var src = window.APP_DATA || { name: '', rows: [] };
  var ds = {
    name: src.name,
    queryAsync: function () { return Promise.resolve({ data: src.rows.slice() }); }
  };
  window.tableau = {
    extensions: {
      initializeAsync: function () { return Promise.resolve(); },
      workbook: { getAllDataSourcesAsync: function () { return Promise.resolve([ds]); } }
    }
  };
})();
