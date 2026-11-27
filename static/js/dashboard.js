/* Nómina BI · gráficos del panel */
(function () {
  "use strict";

  const data = window.__BI__ || {};
  const charts = [];
  const PALETTE = ["#4338ca", "#0d9488", "#f59e0b", "#e11d48", "#0284c7", "#7c3aed", "#65a30d", "#db2777"];

  const css = (name) => getComputedStyle(document.documentElement).getPropertyValue(name).trim();

  const centerText = {
    id: "centerText",
    afterDraw(chart) {
      if (chart.config.type !== "doughnut") return;
      const total = chart.data.datasets[0].data.reduce((a, b) => a + Number(b || 0), 0);
      const { ctx, chartArea } = chart;
      const x = (chartArea.left + chartArea.right) / 2;
      const y = (chartArea.top + chartArea.bottom) / 2;
      ctx.save();
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillStyle = css("--ink");
      ctx.font = '700 26px "Segoe UI", system-ui, sans-serif';
      ctx.fillText(total, x, y - 6);
      ctx.fillStyle = css("--muted");
      ctx.font = '600 10px "Segoe UI", system-ui, sans-serif';
      ctx.fillText("ESTUDIANTES", x, y + 16);
      ctx.restore();
    },
  };

  const baseTooltip = {
    backgroundColor: "#0f172a",
    titleColor: "#f8fafc",
    bodyColor: "#cbd5e1",
    padding: 10,
    cornerRadius: 9,
    displayColors: false,
    titleFont: { size: 11, weight: "600" },
    bodyFont: { size: 11 },
  };

  const baseScales = () => ({
    x: {
      grid: { display: false },
      border: { display: false },
      ticks: { color: css("--faint"), font: { size: 10 } },
    },
    y: {
      beginAtZero: true,
      grid: { color: css("--line-2"), drawTicks: false },
      border: { display: false },
      ticks: { color: css("--faint"), font: { size: 10 }, precision: 0 },
    },
  });

  function destroyAll() {
    while (charts.length) charts.pop().destroy();
  }

  function render() {
    destroyAll();
    if (typeof Chart === "undefined") return;

    Chart.defaults.font.family = '"Segoe UI", Inter, system-ui, sans-serif';
    Chart.defaults.color = css("--muted");

    const meses = document.getElementById("chartMeses");
    if (meses && data.meses) {
      const ctx = meses.getContext("2d");
      const gradient = ctx.createLinearGradient(0, 0, 0, 260);
      gradient.addColorStop(0, "rgba(99,102,241,0.35)");
      gradient.addColorStop(1, "rgba(99,102,241,0.02)");
      charts.push(new Chart(meses, {
        type: "line",
        data: {
          labels: data.meses.labels,
          datasets: [{
            label: "Nacimientos",
            data: data.meses.values,
            borderColor: "#6366f1",
            backgroundColor: gradient,
            fill: true,
            tension: 0.38,
            borderWidth: 2.5,
            pointRadius: 3,
            pointHoverRadius: 6,
            pointBackgroundColor: "#4338ca",
            pointBorderColor: "#fff",
            pointBorderWidth: 2,
          }],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false }, tooltip: baseTooltip },
          scales: baseScales(),
          interaction: { intersect: false, mode: "index" },
        },
      }));
    }

    const prov = document.getElementById("chartProvincias");
    if (prov && data.provincias) {
      charts.push(new Chart(prov, {
        type: "doughnut",
        data: {
          labels: data.provincias.labels,
          datasets: [{
            data: data.provincias.values,
            backgroundColor: PALETTE,
            borderWidth: 0,
            hoverOffset: 6,
            spacing: 2,
          }],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          cutout: "70%",
          plugins: { legend: { display: false }, tooltip: baseTooltip },
        },
        plugins: [centerText],
      }));
    }

    const rangos = document.getElementById("chartRangos");
    if (rangos && data.rangos) {
      charts.push(new Chart(rangos, {
        type: "bar",
        data: {
          labels: data.rangos.labels,
          datasets: [{
            data: data.rangos.values,
            backgroundColor: ["#c7d2fe", "#a5b4fc", "#818cf8", "#6366f1", "#4338ca"],
            borderRadius: 7,
            maxBarThickness: 42,
          }],
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false }, tooltip: baseTooltip },
          scales: baseScales(),
        },
      }));
    }

    const cantones = document.getElementById("chartCantones");
    if (cantones && data.cantones) {
      const scales = baseScales();
      charts.push(new Chart(cantones, {
        type: "bar",
        data: {
          labels: data.cantones.labels,
          datasets: [{
            data: data.cantones.values,
            backgroundColor: "rgba(13,148,136,0.85)",
            hoverBackgroundColor: "#0d9488",
            borderRadius: 6,
            maxBarThickness: 16,
          }],
        },
        options: {
          indexAxis: "y",
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false }, tooltip: baseTooltip },
          scales: {
            x: { ...scales.x, beginAtZero: true, grid: { color: css("--line-2") } },
            y: { grid: { display: false }, border: { display: false }, ticks: { color: css("--ink-2"), font: { size: 11 } } },
          },
        },
      }));
    }
  }

  render();
  let timer = null;
  window.addEventListener("themechange", () => {
    clearTimeout(timer);
    timer = setTimeout(render, 60);
  });
})();
