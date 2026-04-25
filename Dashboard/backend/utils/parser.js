const XLSX = require('xlsx');
const fs = require('fs');
const csv = require('csv-parser');

function normalizeRecord(d, year) {
  return {
    name: d.Name || d.name || d['Student Name'] || 'Unknown',
    city: d.sch_city || d.city || d.City || 'Unknown',
    school: d.sch_name || d.school || d['School Name'] || 'Unknown',
    standard: d.Standard || d.standard || d.Class || 'Unknown',
    group: d.Division || d['School Group'] || d.group || d.Group || d.Stream || 'Unknown',
    score: Number(d.tea_score || d.score || d.Score || d.Marks || d['Total Marks'] || 0) || 0,
    year: year
  };
}

async function parseExcel(filePath, year) {
  try {
    const workbook = XLSX.readFile(filePath);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const json = XLSX.utils.sheet_to_json(worksheet);
    
    return json
      .filter(row => row.Name && (row.tea_score !== undefined || row.score !== undefined))
      .map(row => normalizeRecord(row, year));
  } catch (error) {
    console.error(`Error parsing Excel ${filePath}:`, error);
    return [];
  }
}

async function parseCSV(filePath, year) {
  return new Promise((resolve) => {
    const results = [];
    fs.createReadStream(filePath)
      .pipe(csv())
      .on('data', (data) => results.push(normalizeRecord(data, year)))
      .on('end', () => {
        // Filter valid records
        const validResults = results.filter(d => d.name !== 'Unknown' && d.score >= 0);
        resolve(validResults);
      })
      .on('error', (error) => {
        console.error(`Error parsing CSV ${filePath}:`, error);
        resolve([]);
      });
  });
}

module.exports = {
  parseExcel,
  parseCSV,
  normalizeRecord
};
