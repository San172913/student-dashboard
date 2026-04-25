# Student Performance Dashboard

## How to Run

1. Navigate to the `Dashboard/` directory:
   ```
   cd Dashboard
   ```

2. Start a local server:
   ```
   python -m http.server 8000
   ```

3. Open http://localhost:8000 in your browser.

## Features

- **Data Sources**: SOS results from 2023-2025 (Excel/CSV in `data/`)
- **Filters**: City, Standard, Group, Year
- **Visualizations**: 
  - Overview cards (total students, avg/highest/lowest score)
  - Group-wise bar chart (avg score)
  - School-wise bar chart (top 10 avg score)
  - Year-wise line chart (avg score trend)
- **Table**: Filtered student records (paginated to 100)
- **Dark theme**, responsive design

## Data Structure

Each record normalized to:
```
{
  name, city, school, standard, group, score, year
}
```

Check browser console for "ALL DATA" and load status.

## No setup required
- All libraries via CDN (Chart.js, PapaParse, SheetJS)
- Data files pre-loaded in `data/`
