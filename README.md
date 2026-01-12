Rwanda Student Population Forecast System
A comprehensive data-driven forecasting system for predicting student enrollment across Rwanda's education system from 2023 to 2033. This system integrates demographic trends, poverty rates, net and gross enrollment rates, and gender-disaggregated statistics across all 30 districts and five education levels (Pre-primary through University) to support evidence-based education planning, resource allocation, and infrastructure development for the Ministry of Education.
---
Repository Structure
```
munezero_student_forecast_project/
├── data/                                   # Data storage and management
│   ├── raw/                               # Original, unprocessed source data files
│   ├── processed/                         # Cleaned and transformed datasets ready for analysis
│   └── output/                            # Generated forecast reports and Excel files
│       └── Comprehensive_Student_Forecast.xlsx
│
├── src/                                   # Source code and core application logic
│   ├── scripts/                           
│   │   ├── studentforecast.py            # Main forecast generation script
│   │   ├── merging_source.py             # Data merging and integration utilities
│   │   └── student_prediction.ipynb       # Prediction workflow notebook
│   │
│   └── student_forecast_dashboard.py      # Interactive Streamlit dashboard application
│
├── notebooks/                             # Jupyter notebooks for exploratory analysis
│   ├── 01_data_exploration.ipynb         # Initial data exploration and EDA
│   ├── 02_data_cleaning.ipynb            # Data preprocessing and cleaning steps
│   └── 03_model_development.ipynb         # Forecast model development and testing
│
├── requirements.txt                       # Python package dependencies
├── .gitignore                            # Git version control ignore rules
└── README.md                             # Project documentation 
```
Folder Descriptions
- `data/`: Central data repository organized by processing stage
  - `raw/`: Stores original data files from NISR and Ministry of Education sources
  - `processed/`: Contains cleaned, validated, and merged datasets
  - `output/`: Holds generated forecast Excel files with comprehensive analysis sheets
- `src/`: Contains all executable code and application files
  - `scripts/`: Standalone Python scripts for data processing and forecast generation
  - Main dashboard file for interactive visualization and analysis

- `notebooks/`: Jupyter notebooks for exploratory data analysis, model experimentation, and documentation of the analytical workflow
---
Key Components Location
1. Data Processing Scripts
- Location: `src/scripts/merging_source.py`
- Purpose: Merges population projections, poverty rates, and enrollment data from multiple sources
- Outputs: Consolidated datasets in `data/processed/`
2. Forecast Generation Model
- Location: `src/scripts/studentforecast.py`
- Purpose: Core forecasting engine that generates 10-year student population projections
- Key Features:
  - Population-based projection models
  - Poverty rate adjustments
  - Gender-disaggregated forecasting
  - District and education level breakdowns
- Outputs: `data/output/Comprehensive_Student_Forecast_[timestamp].xlsx`
3. Interactive Dashboard Application
- Location: `src/student_forecast_dashboard.py`
- Purpose: Streamlit-based web application for data visualization and exploration
- Features:
  - National overview with KPIs
  - District-level analysis
  - Gender parity tracking
  - Infrastructure planning calculator
  - Trend analysis and growth rates
  - Data export functionality
4. Analysis Notebooks
- Location: `notebooks/`
  - `01_data_exploration.ipynb`: Initial data quality assessment and statistical summaries
  - `02_data_cleaning.ipynb`: Data cleaning procedures and validation
  - `03_model_development.ipynb`: Model development, testing, and validation

5. Configuration Files
- Location: `requirements.txt` (root directory)
- Purpose: Specifies all Python package dependencies
- Key Packages: pandas, numpy, streamlit, plotly, openpyxl
---
How to Run
Prerequisites
- Python 3.8 or higher
- pip package manager
- Git (for cloning repository)
Installation
Step 1: Clone the Repository
```bash
git clone https://github.com/yourusername/munezero_student_forecast_project.git
cd munezero_student_forecast_project
```
Step 2: Install Dependencies
```bash
pip install -r requirements.txt
```
Running the Forecast Generation
Generate student population forecasts:
```bash
Navigate to scripts directory
cd src/scripts
Run the forecast script
python studentforecast.py
```
Output: Forecast file saved to `data/output/Comprehensive_Student_Forecast_[timestamp].xlsx`
Expected contents:
- Complete_Forecast: Full dataset with all districts and education levels
- District_Summary: Aggregated statistics by district
- Level_Summary: Totals by education level
- Growth_Rates: Year-over-year growth calculations
- Gender_Analysis: Gender parity metrics and trends
Running the Interactive Dashboard
Launch the dashboard locally:
```bash
From project root directory
streamlit run src/student_forecast_dashboard.py
```
Access the dashboard:
- Open your browser and navigate to: `http://localhost:8501`
- The dashboard will automatically load the most recent forecast file from `data/output/`
Dashboard Features:
- Overview: National-level KPIs and enrollment trends
- District Analysis: District-specific deep dives
- Gender Analysis: Gender parity tracking and GPI calculations
- Trend Analysis: Multi-year trend comparisons across districts
- Education Levels: Cross-level enrollment analysis
- Yearly Breakdown: Year-specific snapshots
- Infrastructure Planning: Classroom requirement calculator
- Growth Rates: Growth rate statistics and distributions
- Data Explorer: Interactive data exploration with filters and export
Configuration:
- To change the data folder path, edit line 73 in `src/student_forecast_dashboard.py`:
```python
DATA_FOLDER = r"C:\path\to\your\data\output"
```
Running Jupyter Notebooks
For exploratory analysis:
```bash
Start Jupyter Notebook server
jupyter notebook
Navigate to notebooks/ folder in the browser interface
Open notebooks in recommended order:
1. 01_data_exploration.ipynb
2. 02_data_cleaning.ipynb
3. 03_model_development.ipynb
```
Deployment Options
Streamlit Cloud (Recommended):
1. Push repository to GitHub
2. Visit [streamlit.io/cloud](https://streamlit.io/cloud)
3. Connect your GitHub repository
4. Deploy with one click
5. Dashboard will be accessible via public URL
Local Network Deployment:
```bash
streamlit run src/student_forecast_dashboard.py --server.address 0.0.0.0 --server.port 8501
```
---
Team
| Name                               | Role                                                     | Responsibilities |
MUNEZERO Jean Pierre Abdoul Karim| Project Lead & Data Scientist | Overall project coordination, forecasting model development, statistical analysis, and stakeholder engagement, Data Engineer & Developer, Data pipeline development, ETL processes, dashboard implementation, and technical documentation |
---
Contact
For questions, support, or collaboration:
- Email: jmunezero@mineduc.gov.rw
- Telephone: +250 788 896 457
- Organization: Ministry of Education, Rwanda
- Project Repository: [GitHub Link](https://github.com/yourusername/munezero_student_forecast_project)
---
Acknowledgments
- Rwanda Ministry of Education for data provision, guidance, and project sponsorship
- National Institute of Statistics of Rwanda (NISR) for population projections and demographic data
- Education planning teams across all 30 districts for their input and validation
---

Usage Instructions

This product is intended for education planners, analysts, and researchers who need to
analyze historical student data and generate enrollment forecasts.

Typical Workflow

1. Prepare Data
   - Place all raw datasets (Excel/CSV files) in the `data/` folder.
   - Ensure files follow the expected column structure (e.g., year, district, gender, enrollment).

2. Process and Merge Data
   - Run the data processing script to clean and merge sources:
     ```bash
     python scripts/merging_source.py
     ```
   - The merged dataset will be saved in the `output/` folder (e.g., `Merged_File.xlsx`).

3. Run Forecasting
   - Generate forecasts using:
     ```bash
     python scripts/studentforecast.py
     ```
   - Forecast results and derived tables will be written to the `output/` folder.

4. Explore and Validate Results
   - Open the notebook for interactive review:
     ```bash
     jupyter notebook notebooks/student_prediction.ipynb
     ```
   - Use it to inspect trends, adjust parameters, and validate outputs.

5. Generate Visuals and Reports
   - Run the dashboard or visualization script:
     ```bash
     python scripts/student_forecast_dashboard.py
     ```
   - Charts, images, and presentation-ready files will appear in `output/`.

Expected Outputs

After running the workflow, users will find in `output/`:
- Forecast tables (Excel)
- Trend and projection charts (PNG)
- Presentation materials (PPT)
- Summary files for reporting and decision-making

These outputs are intended to be shared with stakeholders for planning, reporting, and policy discussions.
'''
Last Updated: January 2024  
Version: 1.0.0  
License: MIT License