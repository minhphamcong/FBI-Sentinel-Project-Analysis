import os
import openpyxl

# Tự động định vị thư mục gốc dự án
base_dir = os.path.dirname(os.path.abspath(__file__))
raw_dir = os.path.join(base_dir, "02_Raw_Data")
os.makedirs(raw_dir, exist_ok=True)
excel_path = os.path.join(raw_dir, "evidence_log_raw.xlsx")

wb = openpyxl.Workbook()

# Sheet 1: Evidence_Log
ws1 = wb.active
ws1.title = "Evidence_Log"

# 🌟 Dòng 1 BẮT BUỘC phải là 10 tiêu đề cột tiếng Anh này
headers = [
    "Evidence_ID", "Source_Doc", "Page_Section", "Data_Domain",
    "Raw_Evidence", "Extracted_Metric_Value", "Mapped_PM_Tool",
    "Context_Phase", "Analytical_Note", "Verification_Status"
]
ws1.append(headers)

# Dữ liệu bằng chứng mẫu
sample_rows = [
    ["EVID-COST-001", "DOJ-OIG-06-14", "Page 19, Table 2", "Cost Baseline", "Initial cost estimated at $425M ($305M contractor + $120M PMO/Reserve). Completion target Dec 2009.", 425000000, "Cost Baseline", "Pre-acquisition (2006)", "Ngân sách cơ sở ban đầu theo mô hình Waterfall 4 Phase.", "Verified"],
    ["EVID-COST-002", "DOJ-OIG-07-40", "Page 12, Executive Summary", "Cost Baseline", "Phase 1 completed June 2007 at $83M actual cost ($60.3M Lockheed + $22.9M PMO tools). 57 requirements deferred.", 83000000, "Cost Baseline", "Phase 1 (2006-2007)", "Chi phí thực tế Phase 1; vượt 3 triệu USD so với kế hoạch 80 triệu USD.", "Verified"],
    ["EVID-COST-003", "DOJ-OIG-09-05", "Page 15, Section II", "Cost Baseline", "Rebaselined total budget to $451M (Lockheed contract increased to $335M). Phase 2 split into 4 Segments.", 451000000, "Cost Baseline", "Rebaselining (2008)", "Tái lập đường cơ sở ngân sách 2008 tăng thêm 26 triệu USD do điều chỉnh phạm vi.", "Verified"],
    ["EVID-COST-004", "DOJ-OIG-10-22", "Page 8, Findings", "Cost Baseline", "Phase 2 Segment 4 failure. Full Stop-Work Order issued July 2010. $305M spent on Lockheed contract out of $451M.", 405000000, "Cost Baseline", "Stop-Work Order (2010)", "Chi phí lũy kế dừng ở 405 triệu USD trước khi cắt giảm thầu chính Lockheed Martin.", "Verified"],
    ["EVID-COST-005", "DOJ-OIG-12-08", "Page 22, Financial Review", "Cost Baseline", "Agile transition complete. Final software delivered Feb 2012, deployed July 2012. Total dev cost $441M ($10M below $451M cap).", 441000000, "Cost Baseline", "Agile Transition (2010-2012)", "Chi phí phát triển thực tế theo Agile đạt 441 triệu USD, tiết kiệm 10 triệu USD so với trần 451M.", "Verified"],
    ["EVID-COST-006", "DOJ-OIG-14-31", "Page 30, O&M Audit", "Cost Baseline", "Total program expenditure reached $551.4M by 2014 including $451M dev cap plus $88.1M O&M and Sentinel 1.5 upgrades.", 551400000, "Cost Baseline", "Post-Deployment (2012-2014)", "Tổng chi phí lũy kế bao gồm cả vận hành O&M và nâng cấp Sentinel 1.5.", "Verified"],
    ["EVID-RISK-001", "DOJ-OIG-07-40", "Page 35, Section III", "Risk Register", "Frequent changes in user requirements and scope creep caused software architecture rework in Phase 2.", "Probability: 4, Impact: 5", "Risk Matrix", "Phase 1 (2006-2007)", "Rủi ro biến động yêu cầu người dùng (Scope Creep); ảnh hưởng rất lớn đến tiến độ.", "Verified"],
    ["EVID-RISK-002", "GAO-07-19", "Page 14, Staffing Audit", "Risk Register", "DSS 6-month delay in Top Secret clearance processing for contractor staff created staffing shortages.", "Probability: 4, Impact: 4", "Risk Matrix", "Pre-acquisition (2006)", "Rủi ro thiếu hụt nhân sự do chậm cấp Top Secret Clearance; đẩy chi phí nhân công tăng 25%-40%.", "Verified"],
    ["EVID-RISK-003", "GAO-07-19", "Page 8, Table 1", "Risk Register", "Over-reliance on external support contractors: 77% PMO staffing relying on contractors (60/78 positions).", "Probability: 5, Impact: 4", "Risk Matrix", "Pre-acquisition (2006)", "Rủi ro phụ thuộc nhà thầu tư nhân quá lớn; thiếu lực lượng nòng cốt thuộc chính quyền.", "Verified"],
    ["EVID-RISK-004", "DOJ-OIG-10-03", "Page 25, Performance Audit", "Risk Register", "Slow network response time caused by legacy FBI WAN/LAN infrastructure rather than software flaws.", "Probability: 4, Impact: 4", "Risk Matrix", "Stop-Work Order (2010)", "Rủi ro nghẽn hạ tầng mạng WAN/LAN; buộc FBI chi thêm 6.2M USD nâng cấp phần cứng.", "Verified"],
    ["EVID-RISK-005", "DOJ-OIG-07-40", "Page 42, Data Migration", "Risk Register", "Unstructured data migration from legacy ACS causing schema mismatches and data cleansing delays.", "Probability: 4, Impact: 3", "Risk Matrix", "Phase 1 (2006-2007)", "Rủi ro chuyển đổi dữ liệu từ hệ thống cũ ACS; yêu cầu làm sạch dữ liệu quy mô lớn.", "Verified"],
    ["EVID-RISK-006", "DOJ-OIG-07-03", "Appendix 7, Risk 12", "Risk Register", "Independent Verification and Validation (IV&V) findings not integrated timely into increment design.", "Probability: 3, Impact: 4", "Risk Matrix", "Pre-acquisition (2006)", "Rủi ro độc lập kiểm thử IV&V bị cách ly khỏi chu trình phát triển.", "Verified"],
    ["EVID-RISK-007", "DOJ-OIG-14-31", "Page 18, User Satisfaction", "Risk Register", "User resistance to operational change; Special Agents dissatisfied with search/indexing functions.", "Probability: 3, Impact: 4", "Risk Matrix", "Post-Deployment (2012-2014)", "Rủi ro chấp nhận hệ thống từ phía đặc vụ; đòi hỏi cải tiến giao diện và tính năng tìm kiếm.", "Verified"],
    ["EVID-RISK-008", "GAO-08-716R", "Page 10, Financial Controls", "Risk Register", "Inaccurate contractor invoice billing and property management discrepancies during Phase 1.", "Probability: 3, Impact: 3", "Risk Matrix", "Phase 1 (2006-2007)", "Rủi ro thẩm định hóa đơn nhà thầu và kiểm soát tài sản thiết bị.", "Verified"]
]

for row in sample_rows:
    ws1.append(row)

# Sheet 2: Data_Dictionary
ws2 = wb.create_sheet(title="Data_Dictionary")
ws2.append(["Data_Domain", "Context_Phase", "Mapped_PM_Tool", "Verification_Status"])

wb.save(excel_path)
print(f" Đã khởi tạo lại file Excel chuẩn 10 cột tại: {excel_path}")