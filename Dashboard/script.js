// Global data and charts
let allData = [];
let filteredData = [];
let groupChart, schoolChart, yearChart;
let cities = new Set(), standards = new Set(), groups = new Set(), years = new Set();

// Normalization function
function normalizeRecord(d, year) {
  return {
    name: d.Name || d.name || d['Student Name'] || 'Unknown',
    city: d.sch_city || d.city || d.City || 'Unknown',
    school: d.sch_name || d.school || d['School Name'] || 'Unknown',
    standard: d.Standard || d.standard || d.Class || 'Unknown',
    group: d.Division || d['School Group'] || d.group || d.Group || d.Stream || 'Unknown',
    score: Number(d.tea_score || d.score || d.Score || d.Marks || d['Total Marks'] || 0),
    year: year
  };
}

// Load CSV
async function loadCSV(fileName, year) {
  return new Promise((resolve, reject) => {
    Papa.parse(fileName, {
      header: true,
      skipEmptyLines: true,
      complete: (results) => {
        const data = results.data
          .filter(row => row.Name && (row.tea_score || row.tea_score === 0))
          .map(row => normalizeRecord(row, year));
        console.log(`Loaded ${data.length} records from ${fileName}`);
        resolve(data);
      },
      error: reject
    });
  });
}

// Load Excel
async function loadExcel(fileName, year) {
  try {
    const data = await fileName.arrayBuffer();
    const workbook = XLSX.read(data, {type: 'array'});
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(firstSheet, {header: 1});
    const headers = json[0];
    const rows = json.slice(1).filter(row => row.length > 0);
    
    const dataList = rows.map(row => {
      const obj = {};
      headers.forEach((header, i) => {
        obj[header] = row[i];
      });
      return obj;
    }).filter(row => row.Name && (row.tea_score || row.tea_score === 0))
      .map(row => normalizeRecord(row, year));
    
    console.log(`Loaded ${dataList.length} records from ${fileName}`);
    return dataList;
  } catch (e) {
    console.error(`Error loading ${fileName}:`, e);
    return [];
  }
}

// Load all data
async function loadAllData() {
  const status = document.getElementById('status');
  status.textContent = 'Loading 2023 data...';
  
  let data2023 = await loadExcel('data/sos_2023.xlsx', 2023);
  
  status.textContent = 'Loading 2024 data...';
  let data2024 = await loadExcel('data/sos_2024.xlsx', 2024);
  
  status.textContent = 'Loading 2025 data...';
  let data2025 = await loadCSV('data/sos_2025.csv', 2025);
  
  allData = [...data2023, ...data2024, ...data2025];
  filteredData = [...allData];
  
  console.log('ALL DATA:', allData);
  console.log('TOTAL RECORDS:', allData.length);
  
  status.textContent = `Loaded ${allData.length} total records`;
  
  populateFilters();
  updateOverview();
  updateCharts();
  renderTable();
}

// Populate filter dropdowns
function populateFilters() {
  filteredData.forEach(d => {
    cities.add(d.city);
    standards.add(d.standard);
    groups.add(d.group);
    years.add(d.year.toString());
  });
  
  const citySelect = document.getElementById('filterCity');
  const standardSelect = document.getElementById('filterStandard');
  const groupSelect = document.getElementById('filterGroup');
  const yearSelect = document.getElementById('filterYear');
  
  [...cities].sort().forEach(city => {
    citySelect.add(new Option(city, city));
  });
  [...standards].sort().forEach(std => {
    standardSelect.add(new Option(std, std));
  });
  [...groups].sort().forEach(grp => {
    groupSelect.add(new Option(grp, grp));
  });
  [...years].sort().forEach(yr => {
    yearSelect.add(new Option(yr, yr));
  });
}

// Get filtered data
function getFilteredData() {
  const city = document.getElementById('filterCity').value;
  const standard = document.getElementById('filterStandard').value;
  const group = document.getElementById('filterGroup').value;
  const year = document.getElementById('filterYear').value;
  
  return allData.filter(d => 
    (!city || d.city === city) &&
    (!standard || d.standard === standard) &&
    (!group || d.group === group) &&
    (!year || d.year.toString() === year)
  );
}

// Update overview cards
function updateOverview() {
  const data = getFilteredData();
  if (data.length === 0) return;
  
  const total = data.length;
  const scores = data.map(d => d.score).filter(s => s > 0);
  const avg = scores.length ? (scores.reduce((a,b) => a+b, 0) / scores.length).toFixed(1) : 0;
  const max = Math.max(...scores, 0);
  const min = Math.min(...scores, 0);
  
  document.getElementById('totalStudents').textContent = total;
  document.getElementById('avgScore').textContent = avg;
  document.getElementById('highestScore').textContent = max;
  document.getElementById('lowestScore').textContent = min;
}

// Destroy charts
function destroyCharts() {
  if (groupChart) groupChart.destroy();
  if (schoolChart) schoolChart.destroy();
  if (yearChart) yearChart.destroy();
}

// Get grouped data (average)
function getGroupedData(key) {
  const map = {};
  getFilteredData().forEach(d => {
    if (!map[d[key]]) map[d[key]] = {total: 0, count: 0};
    map[d[key]].total += d.score;
    map[d[key]].count++;
  });
  return Object.entries(map)
    .map(([k, v]) => ({key: k, avg: v.total / v.count}))
    .sort((a,b) => b.avg - a.avg)
    .slice(0, 10); // Top 10
}

// Update charts
function updateCharts() {
  destroyCharts();
  
  // Group chart
  const groupData = getGroupedData('group');
  const groupCtx = document.getElementById('groupChart').getContext('2d');
  groupChart = new Chart(groupCtx, {
    type: 'bar',
    data: {
      labels: groupData.map(d => d.key),
      datasets: [{
        label: 'Average Score',
        data: groupData.map(d => d.avg),
        backgroundColor: 'rgba(59, 130, 246, 0.8)',
        borderColor: '#3b82f6',
        borderWidth: 2
      }]
    },
    options: {
      responsive: true,
      scales: { y: { beginAtZero: true } }
    }
  });
  
  // School chart
  const schoolData = getGroupedData('school');
  const schoolCtx = document.getElementById('schoolChart').getContext('2d');
  schoolChart = new Chart(schoolCtx, {
    type: 'bar',
    data: {
      labels: schoolData.map(d => d.key.slice(0,20) + '...'),
      datasets: [{
        label: 'Average Score',
        data: schoolData.map(d => d.avg),
        backgroundColor: 'rgba(139, 92, 246, 0.8)',
        borderColor: '#8b5cf6',
        borderWidth: 2
      }]
    },
    options: {
      responsive: true,
      scales: { y: { beginAtZero: true } }
    }
  });
  
  // Year chart
  const yearData = getGroupedData('year');
  const yearCtx = document.getElementById('yearChart').getContext('2d');
  yearChart = new Chart(yearCtx, {
    type: 'line',
    data: {
      labels: yearData.map(d => `Year ${d.key}`),
      datasets: [{
        label: 'Average Score',
        data: yearData.map(d => d.avg),
        borderColor: '#10b981',
        backgroundColor: 'rgba(16, 185, 129, 0.2)',
        tension: 0.4,
        fill: true
      }]
    },
    options: {
      responsive: true,
      scales: { y: { beginAtZero: true } }
    }
  });
}

// Render table
function renderTable() {
  const data = getFilteredData();
  const tbody = document.getElementById('tableBody');
  const noData = document.getElementById('noData');
  
  tbody.innerHTML = '';
  if (data.length === 0) {
    noData.style.display = 'block';
    return;
  }
  noData.style.display = 'none';
  
  data.slice(0, 100).forEach(d => { // Limit to 100 for performance
    const row = tbody.insertRow();
    row.innerHTML = `
      <td>${d.name}</td>
      <td>${d.city}</td>
      <td>${d.school}</td>
      <td>${d.standard}</td>
      <td>${d.group}</td>
      <td>${d.year}</td>
      <td>${d.score}</td>
    `;
  });
  
  console.log('FILTERED DATA:', data.slice(0,10)); // Log sample
}

// Apply filters
function applyFilters() {
  filteredData = getFilteredData();
  updateOverview();
  updateCharts();
  renderTable();
}

// File loading with drag/drop support (bonus)
document.addEventListener('DOMContentLoaded', () => {
  loadAllData();
  
  // Listen for filter changes
  ['filterCity', 'filterStandard', 'filterGroup', 'filterYear'].forEach(id => {
    document.getElementById(id).addEventListener('change', applyFilters);
  });
});
