
# Ganga Jamuna — VP Dashboard (v7)

Final, board-ready Streamlit app:
- 5 tabs: **Financials, Sales, Supply Chain, Operations, Purchasing**
- Links **functional KPIs** to **financial KPIs** (ROI, Revenue, COGS, Indirect)
- Robust auto-mapping + manual overrides (sidebar)
- **KeyError-proof** plotting (no crashes if a KPI is missing)
- Aggregates **by Round** across sheets, auto-derives ROI if Rev/COGS/Indirect exist
- Presentation Mode for clean visuals

## Run
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Data
Put your Excel files in `data/` or upload via sidebar.
Default regex matches common Fresh Connection labels:
- Finance: `ROI`, `Realized Revenues`, `Cost of Goods Sold (COGS)`, `Indirect Cost`
- Sales: `Product Average Attained Shelf Life`, `Product Average Achieved Service Level`, `Product Average Forecasting Error`, `Product Obsolescence percent`
- Supply Chain: `Component availability`, `product availability`
- Operations: `Inbound warehouse cube utilization`, `Outbound warehouse cube utilization`, `Production Plan Adherence Percentage`
- Purchasing: `Component Delivery Reliability`, `Component Rejection percentage`, `Component Obsolete percentage`, `Raw Material Cost %`

If names differ, use the **KPI Mapper** to select the correct columns.
