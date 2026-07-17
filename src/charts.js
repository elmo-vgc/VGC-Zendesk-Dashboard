import { ChartJSNodeCanvas } from 'chartjs-node-canvas';

const width = 700;
const height = 380;

const chartCanvas = new ChartJSNodeCanvas({
  width,
  height,
  backgroundColour: 'white',
});

const PALETTE = ['#2563eb', '#16a34a', '#f59e0b', '#dc2626', '#7c3aed', '#0891b2', '#64748b'];

/**
 * Renders a bar chart PNG buffer for a simple label->count map.
 */
export async function renderBarChart(title, dataMap) {
  const labels = Object.keys(dataMap);
  const values = labels.map((l) => dataMap[l]);

  return chartCanvas.renderToBuffer({
    type: 'bar',
    data: {
      labels,
      datasets: [{ label: title, data: values, backgroundColor: PALETTE }],
    },
    options: {
      plugins: {
        legend: { display: false },
        title: { display: true, text: title, font: { size: 16 } },
      },
      scales: { y: { beginAtZero: true, ticks: { precision: 0 } } },
    },
  });
}

/**
 * Renders a doughnut chart PNG buffer for a label->count map.
 */
export async function renderDoughnutChart(title, dataMap) {
  const labels = Object.keys(dataMap);
  const values = labels.map((l) => dataMap[l]);

  return chartCanvas.renderToBuffer({
    type: 'doughnut',
    data: {
      labels,
      datasets: [{ data: values, backgroundColor: PALETTE }],
    },
    options: {
      plugins: {
        legend: { position: 'right' },
        title: { display: true, text: title, font: { size: 16 } },
      },
    },
  });
}

/**
 * Renders a two-bar comparison (e.g. created vs solved) PNG buffer.
 */
export async function renderVolumeChart(volume) {
  return renderBarChart('Ticket Volume', {
    Created: volume.created,
    Solved: volume.solved,
    Open: volume.open,
  });
}
