// Global variables to store our parsed data and the current chart instance
let globalData = [];
let myChart = null;

// Event Listeners
document
  .getElementById("file-upload")
  .addEventListener("change", handleFileUpload);
document
  .getElementById("generate-btn")
  .addEventListener("click", generateChart);

/**
 * Handles the file upload and parses CSV/Excel using SheetJS
 */
function handleFileUpload(e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();

  reader.onload = function (event) {
    const data = new Uint8Array(event.target.result);
    const workbook = XLSX.read(data, { type: "array" });

    // Grab the first sheet
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];

    // Convert to JSON
    globalData = XLSX.utils.sheet_to_json(worksheet);

    if (globalData.length > 0) {
      const headers = Object.keys(globalData[0]);
      populateColumnDropdowns(headers);
    } else {
      alert("The uploaded file appears to be empty.");
    }
  };

  reader.readAsArrayBuffer(file);
}

/**
 * Populates both the Group By and Value select dropdowns
 */
function populateColumnDropdowns(headers) {
  const groupSelect = document.getElementById("column-select");
  const valueSelect = document.getElementById("value-select");

  groupSelect.innerHTML = "";
  valueSelect.innerHTML = "";

  headers.forEach((header) => {
    const option1 = document.createElement("option");
    option1.value = header;
    option1.textContent = header;
    groupSelect.appendChild(option1);

    const option2 = document.createElement("option");
    option2.value = header;
    option2.textContent = header;
    valueSelect.appendChild(option2);
  });

  groupSelect.disabled = false;
  valueSelect.disabled = false;
  document.getElementById("placeholder-text").textContent =
    "Data loaded! Select your options and click Generate.";
}

/**
 * Processes the data based on the selected aggregation and limit
 */
function generateChart() {
  if (globalData.length === 0) {
    alert("Please upload a valid dataset first.");
    return;
  }

  const groupByCol = document.getElementById("column-select").value;
  const valueCol = document.getElementById("value-select").value;
  const aggFunc = document.getElementById("agg-function").value;
  const chartType = document.getElementById("chart-type").value;
  const dataLimit = document.getElementById("data-limit").value;

  if (!groupByCol) return;
  if (!valueCol) {
    alert("Please select a Value Column.");
    return;
  }

  const groups = {};

  // Group data and calculate running metrics
  globalData.forEach((row) => {
    const key = row[groupByCol];
    if (key === undefined || key === null || key === "") return;

    let rawVal = row[valueCol];
    let numVal = parseFloat(rawVal);

    if (!groups[key]) {
      groups[key] = { count: 0, sum: 0, min: Infinity, max: -Infinity };
    }

    // For "Count", we only count it if the cell actually has data in it
    if (rawVal !== undefined && rawVal !== null && rawVal !== "") {
      groups[key].count += 1;
    }

    // For math operations, we only process actual numbers
    if (!isNaN(numVal)) {
      groups[key].sum += numVal;
      groups[key].min = Math.min(groups[key].min, numVal);
      groups[key].max = Math.max(groups[key].max, numVal);
    }
  });

  let rawLabels = Object.keys(groups);
  let rawDataValues = [];

  // Extract final numbers based on selected math function
  rawLabels.forEach((key) => {
    const g = groups[key];
    if (aggFunc === "count") {
      rawDataValues.push(g.count);
    } else if (aggFunc === "sum") {
      rawDataValues.push(g.sum);
    } else if (aggFunc === "avg") {
      rawDataValues.push(
        g.count > 0 ? parseFloat((g.sum / g.count).toFixed(2)) : 0,
      );
    } else if (aggFunc === "min") {
      rawDataValues.push(g.min === Infinity ? 0 : g.min);
    } else if (aggFunc === "max") {
      rawDataValues.push(g.max === -Infinity ? 0 : g.max);
    }
  });

  // Combine, Sort, and Limit Data
  let combinedData = rawLabels.map((label, index) => {
    return { label: label, value: rawDataValues[index] };
  });

  // Sort highest to lowest
  combinedData.sort((a, b) => b.value - a.value);

  // Apply the Top N limit
  if (dataLimit !== "all") {
    const limitNum = parseInt(dataLimit);
    combinedData = combinedData.slice(0, limitNum);
  }

  // Split back into arrays for the chart
  const finalLabels = combinedData.map((item) => item.label);
  const finalDataValues = combinedData.map((item) => item.value);

  let datasetLabel = `${aggFunc.toUpperCase()} of ${valueCol}`;

  renderChart(finalLabels, finalDataValues, chartType, datasetLabel);
}

/**
 * Draws the chart using Chart.js
 */
function renderChart(labels, data, type, datasetLabel) {
  const ctx = document.getElementById("dataChart").getContext("2d");

  document.getElementById("placeholder-text").style.display = "none";
  document.getElementById("dataChart").style.display = "block";

  if (myChart) {
    myChart.destroy();
  }

  const bgColors = labels.map(
    () => `hsla(${Math.random() * 360}, 70%, 60%, 0.7)`,
  );
  const isPieOrDoughnut = type === "pie" || type === "doughnut";

  myChart = new Chart(ctx, {
    type: type,
    data: {
      labels: labels,
      datasets: [
        {
          label: datasetLabel,
          data: data,
          backgroundColor:
            type === "line" ? "rgba(74, 144, 226, 0.2)" : bgColors,
          borderColor: type === "line" ? "rgba(74, 144, 226, 1)" : "#ffffff",
          borderWidth: 1,
          fill: type === "line",
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          display: isPieOrDoughnut,
        },
        tooltip: {
          callbacks: {
            title: function (tooltipItems) {
              return tooltipItems[0].label;
            },
          },
        },
      },
      scales: isPieOrDoughnut
        ? {}
        : {
            x: {
              ticks: {
                callback: function (value) {
                  const label = this.getLabelForValue(value);
                  if (typeof label === "string" && label.length > 15) {
                    return label.substring(0, 15) + "...";
                  }
                  return label;
                },
                maxRotation: 45,
                minRotation: 45,
              },
            },
            y: {
              beginAtZero: true,
            },
          },
    },
  });
}
