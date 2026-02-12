# SGJob Market Analysis Dashboard

A comprehensive Streamlit-based analytics platform for the Singapore job market. This tool provides specialized insights for three distinct personas: Job Seekers, Government Agencies, and Recruiters.

## 🚀 Features

### 👤 Individual (Job Search)
- **Smart Filtering:** Filter by sector, job level, salary range, employment type, and closing date.
- **Competitiveness Metrics:** View apps-per-vacancy ratios and market benchmarks.
- **Visual Discovery:** Interactive charts showing top hiring companies and job titles.

### 🏛️ Government Agency
- **Labor Shortage Index:** Identify sectors with high demand but low application rates.
- **Employment Heatmap:** Track hiring trends across sectors and time periods.
- **Market Trends:** Analyze overall market growth with moving averages and sector breakdowns.

### 🎯 Recruiter
- **Salary Benchmarking:** Statistical distribution (box plots) of salaries by position level.
- **Skills Demand:** AI-powered extraction of in-demand skills (Python, SQL, Cloud, AI/ML, etc.) visualized via treemaps.
- **Hiring Velocity:** Analyze market volume vs. average salary to optimize talent acquisition.

## 🧹 Data Quality & Cleaning
The application includes an automated data quality pipeline that:
- Removes salary outliers and invalid values.
- Standardizes job titles and industry categories.
- Handles duplicate postings.
- Provides a detailed **Data Quality & Cleaning Report** within the UI.

## 🛠️ Installation & Setup

1. **Clone the repository:**
   ```bash
   git clone <repository-url>
   cd Capstone-DS4-Group8-Individual-lily
   ```

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```
   *(Note: Recommended libraries include `streamlit`, `pandas`, `plotly`, `numpy`, and `openpyxl`)*

3. **Run the application:**
   ```bash
   streamlit run app.py
   ```

## 📂 Data Format
The app works best with `SGJobData.csv`. It features a smart column detection system that automatically identifies:
- Job Titles
- Salaries (including range parsing)
- Industry/Categories
- Application and View counts
- Closing dates
