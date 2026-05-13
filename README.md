**Kitchen PNL & Variance Dashboard**


A Streamlit-based data analytics project for a cloud kitchen Profit & Loss dataset. The project creates interactive dashboards for Kitchen Level PNL analysis and Variance Level PNL analysis using Python, Pandas, Plotly, and Streamlit.

**Project Objective**

The objective of this project is to analyze monthly kitchen-level Profit & Loss data and present it through interactive dashboards. The dashboard helps business users understand net revenue, gross margin, contribution margin, EBITDA, variance, and store performance across stores, cities, cohorts, revenue ranges, and monthly periods.
Key Dashboard Requirements Covered Kitchen Level PNL dashboard with filters for store, month, revenue cohort, CM cohort, EBITDA category, EBITDA cohort, EBITDA range, CM range, and revenue range.
Variance Level PNL dashboard using variance categories.

Revenue category buckets:
Below INR 15 lacs
INR 15 to 25 lacs
INR 25 to 35 lacs
INR 35 to 45 lacs
Above INR 45 lacs
Variance buckets:
Var < 2%
Var 2% to 3%
Var 3% to 5%
Var > 5%
Summary of average variance percentage by revenue category.
Store count summary by variance category, revenue range, and month.
Additional insights tab and filtered row-level data tab.

**Project Files**
```text
kitchen_pnl_assignment/
├── app.py
├── Kittchen_PNL_Data.xlsx
├── analysis_notebook.ipynb
├── requirements.txt
├── README.md
├── monthly_trend.csv
├── kitchen_snapshot.csv
├── variance_avg_pct_by_revenue_range.csv
└── variance_store_count_by_revenue_range.csv
```
How to Run
```bash
cd kitchen_pnl_assignment
py -m pip install -r requirements.txt
py -m streamlit run app.py
```
If you use a virtual environment:
```bash
py -3.12 -m venv venv
venv\Scripts\activate
python -m pip install -r requirements.txt
python -m streamlit run app.py
```
Then open the local Streamlit URL shown in the terminal, usually:
```text
http://localhost:8501
```
**Recommended Environment**
Python 3.12 recommended
streamlit==1.40.2
pandas==2.2.3
numpy==2.1.3
plotly==5.24.1
openpyxl==3.1.5
matplotlib==3.9.2

**Summary Insights**
The dataset contains 2,100 store-month records.

There are 344 unique stores across 5 cities.

The data covers 6 months from Oct 2023 to Mar 2024.

Total net revenue is approximately INR 736.12 Cr.

Total EBITDA is approximately INR 143.79 Cr.

Average row-level GM percentage is approximately 58.20%.

Average row-level variance percentage is approximately 0.62%.

Ahmedabad contributes the highest total net revenue in the dataset.

All records fall under the Var < 2% bucket when variance is calculated as VARIANCE / NET_REVENUE.

**Notes**
The assignment asks for CM and CM percentage. The source dataset does not contain a separate contribution margin amount column, so the dashboard derives CM from available post-food-cost margin data and calculates CM percentage as CM divided by net revenue.


<img width="1482" height="601" alt="image" src="https://github.com/user-attachments/assets/b2a13aa4-e01c-4b3f-9ef1-e5320439bf51" />
<img width="1507" height="692" alt="image" src="https://github.com/user-attachments/assets/3d28c50f-b56e-43d4-b647-77e0ad66433f" />
<img width="1513" height="580" alt="image" src="https://github.com/user-attachments/assets/4fbd6994-20d3-4353-9969-5f9ceb7eaffd" />
<img width="1517" height="503" alt="image" src="https://github.com/user-attachments/assets/5fc1473d-1d37-4f85-ae4d-20d7977ca737" />
<img width="1312" height="397" alt="image" src="https://github.com/user-attachments/assets/128c1978-3e10-46b9-bdfd-925f016f8a28" />
