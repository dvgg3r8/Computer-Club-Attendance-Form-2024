function createLineGraph() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendance = ss.getSheetByName("Attendance");
  var graph = ss.getSheetByName("Graph");

  var chts = graph.getCharts();
  for (var i = 0; i < chts.length; i++) graph.removeChart(chts[i]);

  var seriesRange = attendance.getRange(
    "B" + findTotalAttendanceRow(attendance) + ":" +
    getColumnLetter(findTotalAttendanceColumn(attendance) - 1) + findTotalAttendanceRow(attendance)
  );
  var xRange = attendance.getRange("B1:" + getColumnLetter(findTotalAttendanceColumn(attendance) - 1) + "1");

  var xValues = transposeToColumn_(xRange.getValues()[0]);
  var seriesValues = transposeToColumn_(seriesRange.getValues()[0]);

  var range = graph.getRange("A:B");
  range.clearContent();

  graph.getRange("A1:A" + xValues.length).setValues(xValues);
  graph.getRange("B1:B" + seriesValues.length).setValues(seriesValues);

  var dataRange = graph.getRange("A1:B" + graph.getLastRow());

  var options = {
    title: 'The Number Of Attendees Since the Beginning Of Computer Club ',
    legend: { position: 'bottom' },
    width: 600,
    height: 400,
    hAxis: { title: 'Date' },
    vAxis: { title: "Number of Attendees" },
    titleTextStyle: { textAlign: 'center', fontSize: 18, bold: true },
  };

  var chartBuilder = graph.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dataRange)
    .setPosition(8, 3, 0, 0)
    .setOption('title', options.title)
    .setOption('legend', options.legend)
    .setOption('width', options.width)
    .setOption('height', options.height)
    .setOption('hAxis.title', options.hAxis.title)
    .setOption('vAxis.title', options.vAxis.title)
    .setOption('titleTextStyle', options.titleTextStyle);

  graph.insertChart(chartBuilder.build());
}

function pieChart() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ifr = ss.getSheetByName("Initial Form Responses");
  var chart = ss.getSheetByName("Chart");

  var columnFData = ifr.getRange("F2:F").getValues();
  var columnAData = [];

  for (var i = 0; i < columnFData.length; i++) {
    var value = columnFData[i][0];
    if (columnAData.indexOf(value) == -1 && value !== null && value !== "" && value !== " ") {
      columnAData.push(value);
    }
  }

  chart.getRange("A:A").clear();
  chart.getRange("B:B").clear();

  chart.getRange(1, 1, columnAData.length, 1)
    .setValues(columnAData.map(function (value) { return [value]; }));

  for (var j = 0; j < columnAData.length; j++) {
    var count = 0;
    for (var k = 0; k < columnFData.length; k++) {
      if (columnFData[k][0] === columnAData[j]) count++;
    }
    chart.getRange(j + 1, 2).setValue(count);
  }

  var chts = chart.getCharts();
  for (var c = 0; c < chts.length; c++) chart.removeChart(chts[c]);

  var range = chart.getRange("A:B");
  var pie = chart.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(range)
    .setPosition(6, 4, 0, 0)
    .setOption("title", "Percentage of Each Group")
    .build();

  chart.insertChart(pie);
}
