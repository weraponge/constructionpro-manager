# ConstructionPro Manager

A comprehensive, Excel-driven construction project management dashboard covering the full project lifecycle.

![Dashboard Preview](preview.png)

## Features

**11 Interactive Modules:**

| Module | Description |
|--------|-------------|
| 📊 **Dashboard** | KPIs, earned value analysis, budget allocation, live alerts |
| 🧮 **Cost Estimate** | CSI division breakdown, estimate vs actuals, confidence scoring |
| 💰 **Budget** | Budget vs actual vs forecast, change order log, variance tracking |
| 👷 **Resources** | Workforce loading curves, crew allocation, equipment registry |
| 🚚 **Procurement** | Material tracker with lead times, supplier scorecards, spend analysis |
| 📅 **Planning** | Gantt schedule, milestones timeline, critical path analysis |
| 📈 **Evaluation** | SPI/CPI gauges, performance radar, risk register |
| 📝 **Smart Contracts** | Contract registry, milestone-to-payment workflow, Sankey payment flow |
| 🏦 **Financial** | Cash flow projections, monthly expenditure, draw schedule |
| 🔧 **After-Service** | Punch list, warranty tracker, preventive maintenance schedule |
| 🏗️ **Site Management** | Safety trends (TRIR), weather/conditions, daily inspection log |

## How It Works

```
┌─────────────────────┐     ┌──────────────────┐     ┌─────────────────────────┐
│  Excel Workbook     │     │  Python Script    │     │  HTML Dashboard         │
│  (Your Data)        │ ──▶ │  (Converter)      │ ──▶ │  (Interactive Charts)   │
│                     │     │                   │     │                         │
│  12 sheets with     │     │  Reads .xlsx      │     │  Reads .json            │
│  blue editable      │     │  Outputs .json    │     │  Renders 11 tabs        │
│  cells              │     │                   │     │  with Highcharts        │
└─────────────────────┘     └──────────────────┘     └─────────────────────────┘
```

## Quick Start

### Prerequisites
- Python 3.7+
- `openpyxl` library (`pip install openpyxl`)
- A modern web browser

### Setup

1. **Clone the repo:**
   ```bash
   git clone https://github.com/YOUR_USERNAME/constructionpro-manager.git
   cd constructionpro-manager
   ```

2. **Install dependencies:**
   ```bash
   pip install openpyxl
   ```

3. **Edit the Excel workbook:**
   Open `ConstructionPro-Data.xlsx` and replace the sample data with your project numbers. Blue-colored cells are editable input fields.

4. **Generate the dashboard data:**
   ```bash
   python update_dashboard.py
   ```

5. **View the dashboard:**
   ```bash
   # Option A: Simple HTTP server (recommended)
   python -m http.server 8000
   # Then open http://localhost:8000/ConstructionPro-Dashboard.html

   # Option B: Open directly (may have CORS issues in some browsers)
   open ConstructionPro-Dashboard.html
   ```

## Excel Workbook Structure

The workbook contains 12 sheets:

| Sheet | Content | Key Fields |
|-------|---------|------------|
| Project Info | Master project details | Name, dates, budget, type |
| Cost Estimate | CSI division cost breakdown | Division, cost, confidence, status |
| Budget Tracking | Monthly budget vs actual | Budget, actual, cumulative |
| Change Orders | Change order log | CO#, amount, impact, status |
| Resources | Workforce & equipment | Trade headcounts by month, equipment registry |
| Procurement | Material orders & suppliers | Material, supplier, PO, cost, lead time, status |
| Planning | Milestones & schedule | Activity, start/end dates, duration, float |
| Risk Register | Project risks | Probability, impact, score, mitigation |
| Contracts | Contract management | Contractor, type, value, milestones, compliance |
| Financial | Draw schedule & financing | Draw amounts, retainage, status |
| After-Service | Warranties & punch list | System warranties, punch list items |
| Site Management | Inspections & safety | Inspection log, safety metrics by month |

## Tech Stack

- **Data Layer:** Excel (.xlsx) via openpyxl
- **Charts:** [Highcharts](https://www.highcharts.com/) 12.1.2 (CDN)
- **Icons:** [Font Awesome](https://fontawesome.com/) 6.5
- **Styling:** Pure CSS (no frameworks)
- **No backend required** — runs entirely in the browser

## Customization

### Adding New Cost Divisions
1. Insert rows in the `Cost Estimate` sheet (between existing data and SUBTOTAL row)
2. Re-run `update_dashboard.py`

### Adding New Trades
1. Insert rows in the `Resources` sheet (between existing trades and TOTAL row)
2. Fill in monthly headcounts
3. Re-run `update_dashboard.py`

### Changing the Contingency Rate
1. Edit the formula in `Cost Estimate` sheet, cell C13 (change `0.05` to your rate)
2. Update the `Contingency %` in `Project Info` sheet

## File Structure

```
constructionpro-manager/
├── ConstructionPro-Data.xlsx       # Master data workbook (edit this)
├── ConstructionPro-Data.json       # Generated data (auto-created)
├── ConstructionPro-Dashboard.html  # Interactive dashboard
├── ConstructionPro-Manager.html    # Standalone demo (hardcoded data)
├── update_dashboard.py             # Excel → JSON converter
├── .gitignore
├── LICENSE
└── README.md
```

## License

MIT License — see [LICENSE](LICENSE) for details.

## Contributing

1. Fork the repo
2. Create a feature branch (`git checkout -b feature/new-module`)
3. Commit your changes (`git commit -am 'Add new module'`)
4. Push to the branch (`git push origin feature/new-module`)
5. Open a Pull Request
