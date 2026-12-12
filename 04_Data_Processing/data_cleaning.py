import os
import pandas as pd

def process_evidence_log(base_dir):
    raw_file = os.path.join(base_dir, "02_Raw_Data", "evidence_log_raw.xlsx")
    clean_dir = os.path.join(base_dir, "03_Cleaned_Data")
    os.makedirs(clean_dir, exist_ok=True)
    
    if not os.path.exists(raw_file):
        raise FileNotFoundError(f"Không tìm thấy file dữ liệu thô tại: {raw_file}")
        
    print(f"Đang đọc dữ liệu từ: {raw_file}...")
    df_raw = pd.read_excel(raw_file, sheet_name="Evidence_Log")
    df_raw.columns = [str(col).strip() for col in df_raw.columns]
    
    # Check core columns
    required_cols = ["Evidence_ID", "Data_Domain", "Mapped_PM_Tool"]
    for col in required_cols:
        if col not in df_raw.columns:
            raise KeyError(f"Thiếu cột bắt buộc '{col}'. Các cột hiện có: {df_raw.columns.tolist()}")


    # 1. COST BASELINE

    print("\n[1/4] Đang xử lý dữ liệu Cost Baseline...")
    df_cost = df_raw[
        (df_raw["Data_Domain"].astype(str).str.strip().str.lower() == "cost baseline") |
        (df_raw["Mapped_PM_Tool"].astype(str).str.strip().str.lower() == "cost baseline")
    ].copy()
    
    cost_mapping = {
        "EVID-COST-001": {"Phase_Name": "01. Pre-acquisition Baseline (2006)", "Baseline_Cost_USD": 425000000, "Actual_Cost_USD": 0, "Variance_USD": 0},
        "EVID-COST-002": {"Phase_Name": "02. Phase 1 Actual (2007)", "Baseline_Cost_USD": 80000000, "Actual_Cost_USD": 83000000, "Variance_USD": -3000000},
        "EVID-COST-003": {"Phase_Name": "03. Rebaselined Target (2008)", "Baseline_Cost_USD": 451000000, "Actual_Cost_USD": 165000000, "Variance_USD": -26000000},
        "EVID-COST-004": {"Phase_Name": "04. Stop-Work Order Cost (2010)", "Baseline_Cost_USD": 451000000, "Actual_Cost_USD": 405000000, "Variance_USD": -46000000},
        "EVID-COST-005": {"Phase_Name": "05. Agile Final Dev Cost (2012)", "Baseline_Cost_USD": 451000000, "Actual_Cost_USD": 441000000, "Variance_USD": 10000000},
        "EVID-COST-006": {"Phase_Name": "06. Total Cumulative O&M (2014)", "Baseline_Cost_USD": 551400000, "Actual_Cost_USD": 551400000, "Variance_USD": 0}
    }
    
    clean_cost_rows = []
    for _, row in df_cost.iterrows():
        ev_id = str(row["Evidence_ID"]).strip()
        meta = cost_mapping.get(ev_id, {
            "Phase_Name": str(row.get("Context_Phase", "")),
            "Baseline_Cost_USD": float(row["Extracted_Metric_Value"]) if pd.notnull(row.get("Extracted_Metric_Value")) else 0,
            "Actual_Cost_USD": float(row["Extracted_Metric_Value"]) if pd.notnull(row.get("Extracted_Metric_Value")) else 0,
            "Variance_USD": 0
        })
        clean_cost_rows.append({
            "Evidence_ID": ev_id,
            "Source_Doc": row.get("Source_Doc", ""),
            "Page_Section": row.get("Page_Section", ""),
            "Context_Phase": row.get("Context_Phase", ""),
            "Phase_Name": meta["Phase_Name"],
            "Baseline_Cost_USD": meta["Baseline_Cost_USD"],
            "Actual_Cost_USD": meta["Actual_Cost_USD"],
            "Variance_USD": meta["Variance_USD"],
            "Raw_Evidence": row.get("Raw_Evidence", ""),
            "Analytical_Note": row.get("Analytical_Note", ""),
            "Verification_Status": row.get("Verification_Status", "")
        })
    df_cost_clean = pd.DataFrame(clean_cost_rows)
    cost_csv_path = os.path.join(clean_dir, "project_cost_clean.csv")
    df_cost_clean.to_csv(cost_csv_path, index=False, encoding="utf-8-sig")
    print(f" Đã xuất: {cost_csv_path} ({len(df_cost_clean)} bản ghi)")

    # 2. RISK REGISTER

    print("\n[2/4] Đang xử lý dữ liệu Risk Register...")
    df_risk = df_raw[
        (df_raw["Data_Domain"].astype(str).str.strip().str.lower() == "risk register") |
        (df_raw["Mapped_PM_Tool"].astype(str).str.strip().str.lower().isin(["risk register", "risk matrix"]))
    ].copy()
    
    risk_details = {
        "EVID-RISK-001": {"Risk_Code": "RSK-01", "Risk_Title": "Scope Creep & Changing Requirements", "Probability": 4, "Impact": 5, "Category": "Requirements"},
        "EVID-RISK-002": {"Risk_Code": "RSK-02", "Risk_Title": "Top Secret Clearance Delays", "Probability": 4, "Impact": 4, "Category": "Staffing"},
        "EVID-RISK-003": {"Risk_Code": "RSK-03", "Risk_Title": "Over-reliance on External Contractors (77%)", "Probability": 5, "Impact": 4, "Category": "Governance"},
        "EVID-RISK-004": {"Risk_Code": "RSK-04", "Risk_Title": "Legacy Network Response Bottleneck", "Probability": 4, "Impact": 4, "Category": "Infrastructure"},
        "EVID-RISK-005": {"Risk_Code": "RSK-05", "Risk_Title": "Legacy ACS Unstructured Data Cleansing", "Probability": 4, "Impact": 3, "Category": "Data Migration"},
        "EVID-RISK-006": {"Risk_Code": "RSK-06", "Risk_Title": "IV&V Testing Integration Disconnect", "Probability": 3, "Impact": 4, "Category": "Quality Assurance"},
        "EVID-RISK-007": {"Risk_Code": "RSK-07", "Risk_Title": "User Resistance & Adoption Deficits", "Probability": 3, "Impact": 4, "Category": "Change Management"},
        "EVID-RISK-008": {"Risk_Code": "RSK-08", "Risk_Title": "Contractor Invoice Billing Discrepancies", "Probability": 3, "Impact": 3, "Category": "Procurement"}
    }
    
    clean_risk_rows = []
    for idx, row in df_risk.iterrows():
        ev_id = str(row["Evidence_ID"]).strip()
        r_info = risk_details.get(ev_id, {
            "Risk_Code": f"RSK-{idx+1:02d}", "Risk_Title": str(row.get("Raw_Evidence", ""))[:50] + "...",
            "Probability": 3, "Impact": 3, "Category": "General"
        })
        prob, imp = r_info["Probability"], r_info["Impact"]
        risk_score = prob * imp
        risk_level = "Critical" if risk_score >= 15 else ("High" if risk_score >= 12 else ("Medium" if risk_score >= 6 else "Low"))
        
        clean_risk_rows.append({
            "Risk_Code": r_info["Risk_Code"], "Risk_Title": r_info["Risk_Title"], "Evidence_ID": ev_id,
            "Source_Doc": row.get("Source_Doc", ""), "Page_Section": row.get("Page_Section", ""),
            "Category": r_info["Category"], "Probability": prob, "Impact": imp,
            "Risk_Score": risk_score, "Risk_Level": risk_level, "Context_Phase": row.get("Context_Phase", ""),
            "Raw_Evidence": row.get("Raw_Evidence", ""), "Analytical_Note": row.get("Analytical_Note", ""),
            "Verification_Status": row.get("Verification_Status", "")
        })
    df_risk_clean = pd.DataFrame(clean_risk_rows)
    risk_csv_path = os.path.join(clean_dir, "project_risks_clean.csv")
    df_risk_clean.to_csv(risk_csv_path, index=False, encoding="utf-8-sig")
    print(f" Đã xuất: {risk_csv_path} ({len(df_risk_clean)} bản ghi)")

    # 3. SCHEDULE / TIMELINE

    print("\n[3/4] Đang xử lý dữ liệu Schedule / Timeline...")
    df_time = df_raw[
        (df_raw["Data_Domain"].astype(str).str.strip().str.lower().str.contains("schedule|timeline")) |
        (df_raw["Mapped_PM_Tool"].astype(str).str.strip().str.lower().isin(["gantt chart", "milestone chart", "sprint backlog", "burndown chart"]))
    ].copy()
    
    clean_time_rows = []
    for idx, row in df_time.iterrows():
        ev_id = str(row["Evidence_ID"]).strip()
        clean_time_rows.append({
            "Milestone_ID": f"MS-{idx+1:02d}",
            "Evidence_ID": ev_id,
            "Source_Doc": row.get("Source_Doc", ""),
            "Page_Section": row.get("Page_Section", ""),
            "Context_Phase": row.get("Context_Phase", ""),
            "Mapped_PM_Tool": row.get("Mapped_PM_Tool", ""),
            "Metric_Value": row.get("Extracted_Metric_Value", ""),
            "Raw_Evidence": row.get("Raw_Evidence", ""),
            "Analytical_Note": row.get("Analytical_Note", ""),
            "Verification_Status": row.get("Verification_Status", "")
        })
    df_time_clean = pd.DataFrame(clean_time_rows)
    time_csv_path = os.path.join(clean_dir, "project_timeline_clean.csv")
    df_time_clean.to_csv(time_csv_path, index=False, encoding="utf-8-sig")
    print(f" Đã xuất: {time_csv_path} ({len(df_time_clean)} bản ghi)")

    # 4. HUMAN CAPITAL / RESOURCES

    print("\n[4/4] Đang xử lý dữ liệu Human Capital / Resources...")
    df_res = df_raw[
        (df_raw["Data_Domain"].astype(str).str.strip().str.lower().str.contains("human capital|resource")) |
        (df_raw["Mapped_PM_Tool"].astype(str).str.strip().str.lower().isin(["raci matrix", "resource histogram", "org chart", "stakeholder matrix", "resource risk"]))
    ].copy()
    
    clean_res_rows = []
    for idx, row in df_res.iterrows():
        ev_id = str(row["Evidence_ID"]).strip()
        clean_res_rows.append({
            "Resource_Metric_ID": f"RES-{idx+1:02d}",
            "Evidence_ID": ev_id,
            "Source_Doc": row.get("Source_Doc", ""),
            "Page_Section": row.get("Page_Section", ""),
            "Context_Phase": row.get("Context_Phase", ""),
            "Mapped_PM_Tool": row.get("Mapped_PM_Tool", ""),
            "Metric_Value": row.get("Extracted_Metric_Value", ""),
            "Raw_Evidence": row.get("Raw_Evidence", ""),
            "Analytical_Note": row.get("Analytical_Note", ""),
            "Verification_Status": row.get("Verification_Status", "")
        })
    df_res_clean = pd.DataFrame(clean_res_rows)
    res_csv_path = os.path.join(clean_dir, "project_resources_clean.csv")
    df_res_clean.to_csv(res_csv_path, index=False, encoding="utf-8-sig")
    print(f" Đã xuất: {res_csv_path} ({len(df_res_clean)} bản ghi)")

if __name__ == "__main__":
    project_path = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    process_evidence_log(project_path)