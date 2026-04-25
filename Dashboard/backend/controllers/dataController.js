const { parseExcel, parseCSV } = require('../utils/parser');
const path = require('path');

async function getAllData(req, res) {
  try {
    const dataDir = path.join(__dirname, '../../data');
    
    // Parse Excel files
    const data2023 = await parseExcel(path.join(dataDir, 'sos_2023.xlsx'), 2023);
    const data2024 = await parseExcel(path.join(dataDir, 'sos_2024.xlsx'), 2024);
    
    // Parse CSV file
    const data2025 = await parseCSV(path.join(dataDir, 'sos_2025.csv'), 2025);
    
    // Merge all datasets
    const allData = [...data2023, ...data2024, ...data2025];
    
    console.log(`Merged data: ${data2023.length} + ${data2024.length} + ${data2025.length} = ${allData.length} records`);
    
    res.json({
      success: true,
      totalRecords: allData.length,
      data: allData
    });
  } catch (error) {
    console.error('Error in getAllData:', error);
    res.status(500).json({ success: false, error: 'Failed to process data' });
  }
}

module.exports = {
  getAllData
};
