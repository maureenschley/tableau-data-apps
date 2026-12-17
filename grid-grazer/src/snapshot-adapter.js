// Expand the compact snapshot rows into the shape queryAsync returns on Tableau Cloud.
(function () {
  var s = window.GRID_GRAZER_SNAPSHOT;
  window.APP_DATA = {
    name: 'Superstore Datasource',
    rows: s.rows.map(function (line) {
      var p = line.split('|');
      return { 'Sub-Category': p[0], 'City': p[1], 'State/Province': p[2],
               'Month': p[3] + '-01T00:00:00', 'Units': Number(p[4]), 'Sales': Number(p[5]) };
    })
  };
})();
