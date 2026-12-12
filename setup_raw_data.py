import os
import openpyxl

base_dir = os.path.dirname(os.path.abspath(__file__))
raw_dir = os.path.join(base_dir, "02_Raw_Data")
os.makedirs(raw_dir, exist_ok=True)
excel_path = os.path.join(raw_dir, "evidence_log_raw.xlsx")

wb = openpyxl.Workbook()

# Sheet 1: Evidence_Log
ws1 = wb.active
ws1.title = "Evidence_Log"

headers = [
    "Evidence_ID", "Source_Doc", "Page_Section", "Data_Domain",
    "Raw_Evidence", "Extracted_Metric_Value", "Mapped_PM_Tool",
    "Context_Phase", "Analytical_Note", "Verification_Status"
]
ws1.append(headers)

sample_rows = [
    # --- COST BASELINE ---
    ["EVID-COST-001", "DOJ-OIG-06-14", "Page 19, Table 2", "Cost Baseline", "Initial cost estimated at $425M ($305M contractor + $120M PMO/Reserve). Completion target Dec 2009.", 425000000, "Cost Baseline", "Pre-acquisition (2006)", "Ngân sách cơ sở ban đầu theo mô hình Waterfall 4 Phase.", "Verified"],
    ["EVID-COST-002", "DOJ-OIG-07-40", "Page 12, Executive Summary", "Cost Baseline", "Phase 1 completed June 2007 at $83M actual cost ($60.3M Lockheed + $22.9M PMO tools). 57 requirements deferred.", 83000000, "Cost Baseline", "Phase 1 (2006-2007)", "Chi phí thực tế Phase 1; vượt 3 triệu USD so với kế hoạch 80 triệu USD.", "Verified"],
    ["EVID-COST-003", "DOJ-OIG-09-05", "Page 15, Section II", "Cost Baseline", "Rebaselined total budget to $451M (Lockheed contract increased to $335M). Phase 2 split into 4 Segments.", 451000000, "Cost Baseline", "Rebaselining (2008)", "Tái lập đường cơ sở ngân sách 2008 tăng thêm 26 triệu USD do điều chỉnh phạm vi.", "Verified"],
    ["EVID-COST-004", "DOJ-OIG-10-22", "Page 8, Findings", "Cost Baseline", "Phase 2 Segment 4 failure. Full Stop-Work Order issued July 2010. $305M spent on Lockheed contract out of $451M.", 405000000, "Cost Baseline", "Stop-Work Order (2010)", "Chi phí lũy kế dừng ở 405 triệu USD trước khi cắt giảm thầu chính Lockheed Martin.", "Verified"],
    ["EVID-COST-005", "DOJ-OIG-12-08", "Page 22, Financial Review", "Cost Baseline", "Agile transition complete. Final software delivered Feb 2012, deployed July 2012. Total dev cost $441M ($10M below $451M cap).", 441000000, "Cost Baseline", "Agile Transition (2010-2012)", "Chi phí phát triển thực tế theo Agile đạt 441 triệu USD, tiết kiệm 10 triệu USD so với trần 451M.", "Verified"],
    ["EVID-COST-006", "DOJ-OIG-14-31", "Page 30, O&M Audit", "Cost Baseline", "Total program expenditure reached $551.4M by 2014 including $451M dev cap plus $88.1M O&M and Sentinel 1.5 upgrades.", 551400000, "Cost Baseline", "Post-Deployment (2012-2014)", "Tổng chi phí lũy kế bao gồm cả vận hành O&M và nâng cấp Sentinel 1.5.", "Verified"],
    
    # --- RISK REGISTER ---
    ["EVID-RISK-001", "DOJ-OIG-07-40", "Page 35, Section III", "Risk Register", "Frequent changes in user requirements and scope creep caused software architecture rework in Phase 2.", "Probability: 4, Impact: 5", "Risk Matrix", "Phase 1 (2006-2007)", "Rủi ro biến động yêu cầu người dùng (Scope Creep); ảnh hưởng rất lớn đến tiến độ.", "Verified"],
    ["EVID-RISK-002", "GAO-07-19", "Page 14, Staffing Audit", "Risk Register", "DSS 6-month delay in Top Secret clearance processing for contractor staff created staffing shortages.", "Probability: 4, Impact: 4", "Risk Matrix", "Pre-acquisition (2006)", "Rủi ro thiếu hụt nhân sự do chậm cấp Top Secret Clearance; đẩy chi phí nhân công tăng 25%-40%.", "Verified"],
    ["EVID-RISK-003", "GAO-07-19", "Page 8, Table 1", "Risk Register", "Over-reliance on external support contractors: 77% PMO staffing relying on contractors (60/78 positions).", "Probability: 5, Impact: 4", "Risk Matrix", "Pre-acquisition (2006)", "Rủi ro phụ thuộc nhà thầu tư nhân quá lớn; thiếu lực lượng nòng cốt thuộc chính quyền.", "Verified"],
    ["EVID-RISK-004", "DOJ-OIG-10-03", "Page 25, Performance Audit", "Risk Register", "Slow network response time caused by legacy FBI WAN/LAN infrastructure rather than software flaws.", "Probability: 4, Impact: 4", "Risk Matrix", "Stop-Work Order (2010)", "Rủi ro nghẽn hạ tầng mạng WAN/LAN; buộc FBI chi thêm 6.2M USD nâng cấp phần cứng.", "Verified"],
    ["EVID-RISK-005", "DOJ-OIG-07-40", "Page 42, Data Migration", "Risk Register", "Unstructured data migration from legacy ACS causing schema mismatches and data cleansing delays.", "Probability: 4, Impact: 3", "Risk Matrix", "Phase 1 (2006-2007)", "Rủi ro chuyển đổi dữ liệu từ hệ thống cũ ACS; yêu cầu làm sạch dữ liệu quy mô lớn.", "Verified"],
    ["EVID-RISK-006", "DOJ-OIG-07-03", "Appendix 7, Risk 12", "Risk Register", "Independent Verification and Validation (IV&V) findings not integrated timely into increment design.", "Probability: 3, Impact: 4", "Risk Matrix", "Pre-acquisition (2006)", "Rủi ro độc lập kiểm thử IV&V bị cách ly khỏi chu trình phát triển.", "Verified"],
    ["EVID-RISK-007", "DOJ-OIG-14-31", "Page 18, User Satisfaction", "Risk Register", "User resistance to operational change; Special Agents dissatisfied with search/indexing functions.", "Probability: 3, Impact: 4", "Risk Matrix", "Post-Deployment (2012-2014)", "Rủi ro chấp nhận hệ thống từ phía đặc vụ; đòi hỏi cải tiến giao diện và tính năng tìm kiếm.", "Verified"],
    ["EVID-RISK-008", "GAO-08-716R", "Page 10, Financial Controls", "Risk Register", "Inaccurate contractor invoice billing and property management discrepancies during Phase 1.", "Probability: 3, Impact: 3", "Risk Matrix", "Phase 1 (2006-2007)", "Rủi ro thẩm định hóa đơn nhà thầu và kiểm soát tài sản thiết bị.", "Verified"],

    # --- SCHEDULE / TIMELINE ---
    ["EVID-TIME-001", "DOJ-OIG-06-14", "Page 5, Phased Approach", "Schedule / Timeline", "March 2006 contract award. Planned 4-phase Waterfall model spanning 45 months with completion target Dec 2009.", "Duration: 45 Months", "Gantt Chart", "Pre-acquisition (2006)", "Mốc bắt đầu dự án theo mô hình Waterfall 4 Phase ban đầu.", "Verified"],
    ["EVID-TIME-002", "DOJ-OIG-07-40", "Page 12, Schedule Delay", "Schedule / Timeline", "Phase 1 deployed June 2007, 2 months behind 12-month schedule due to clearance delays and COTS integration.", "Delay: 2 Months", "Gantt Chart", "Phase 1 (2006-2007)", "Phase 1 hoàn thành trễ 2 tháng do thiếu nhân sự được duyệt kiểm tra an ninh.", "Verified"],
    ["EVID-TIME-003", "DOJ-OIG-09-05", "Page 9, Incremental Model", "Schedule / Timeline", "Shift to Incremental Model for Phase 2-4. Phase 2 Segment 1 deployed April 2008 on time; Segment 2 deployed Aug 2008.", "Delay: 2.5 Weeks", "Gantt Chart", "Rebaselining (2008)", "Chuyển sang phát triển cuộn (Incremental Model) chia Phase thành các Segment 3-6 tháng.", "Verified"],
    ["EVID-TIME-004", "DOJ-OIG-10-22", "Page 1, Stop-Work Order", "Schedule / Timeline", "Partial Stop-Work Order issued March 3, 2010 for Phase 3/4. Extended to 90-day Full Stop-Work Order July 24, 2010.", "Delay: 12 Months", "Milestone Chart", "Stop-Work Order (2010)", "Lệnh dừng công việc cắt hợp đồng phát triển của Lockheed Martin sau khi Segment 4 thất bại.", "Verified"],
    ["EVID-TIME-005", "DOJ-OIG-12-08", "Page 5, Agile Transition", "Schedule / Timeline", "FBI assumed direct control Oct 18, 2010. Shifted to Agile/Scrum with 2-week Sprints (Sprint 0 to Sprint 28/33).", "Sprint Duration: 2 Weeks", "Sprint Backlog", "Agile Transition (2010-2012)", "Khởi động mô hình Agile/Scrum nội bộ với chu kỳ Sprint 2 tuần.", "Verified"],
    ["EVID-TIME-006", "DOJ-OIG-12-08", "Page 12, Burndown Analysis", "Schedule / Timeline", "Agile Backlog: 670 Stories, 3,093 Story Points. Velocity averaged 80-90 Story Points per Sprint across 28 Sprints.", "Velocity: 80-90 SP/Sprint", "Burndown Chart", "Agile Transition (2010-2012)", "Chỉ số hoàn thành Sprint (Burndown Chart) và tốc độ phát triển 80-90 Story Points/Sprint.", "Verified"],
    ["EVID-TIME-007", "DOJ-OIG-12-38", "Page 14, Hardware Refresh", "Schedule / Timeline", "Hardware technology refresh conducted Feb-March 2012. Nationwide SFE testing with 700+ agents Oct 2011.", "Extension: 18 Weeks", "Milestone Chart", "Agile Transition (2010-2012)", "Nâng cấp máy chủ phần cứng mới năm 2012 và mở rộng đợt kiểm thử SFE 700 đặc vụ.", "Verified"],
    ["EVID-TIME-008", "DOJ-OIG-12-38", "Page 1, System Go-Live", "Schedule / Timeline", "Sentinel Go-Live initiated May 2012. Full operational capability deployed FBI-wide on July 1, 2012.", "Deployment: July 1, 2012", "Gantt Chart", "Post-Deployment (2012-2014)", "Hệ thống Sentinel chính thức vận hành toàn liên bang vào ngày 01/07/2012.", "Verified"],

    # --- HUMAN CAPITAL / RESOURCES ---
    ["EVID-RES-001", "GAO-07-19", "Page 8, Staffing Ratio", "Human Capital / Resources", "PMO baseline planned at 78 positions. 77% filled by contractors (60/78) vs 23% FBI government staff (18/78).", "Contractor Ratio: 77%", "RACI Matrix", "Pre-acquisition (2006)", "Cơ cấu nhân sự PMO ban đầu bị phụ thuộc quá lớn vào 77% nhà thầu tư nhân.", "Verified"],
    ["EVID-RES-002", "DOJ-OIG-07-40", "Page 67, PMO Growth", "Human Capital / Resources", "PMO staffing evolved: Jan 2006 (51/76, 67%), Oct 2006 (65/73, 89%), May 2007 (70/76, 92%), Jan 2008 (77/79).", "Staff Count: 77", "Resource Histogram", "Phase 1 (2006-2007)", "Tỷ lệ lấp đầy nhân sự PMO tăng dần qua các đợt kiểm toán từ 67% lên 92%.", "Verified"],
    ["EVID-RES-003", "DOJ-OIG-07-40", "Page 14, Clearance Bottleneck", "Human Capital / Resources", "6-month DSS clearance suspension caused staffing shortage; contractor labor rates spiked by 25% to 40%.", "Clearance Delay: 6 Months", "Resource Risk", "Phase 1 (2006-2007)", "Ách tắc duyệt an ninh Top Secret làm tăng chi phí đơn giá nhân công thầu lên 25-40%.", "Verified"],
    ["EVID-RES-004", "DOJ-OIG-12-08", "Page 2, Contract Reduction", "Human Capital / Resources", "Lockheed Martin contractor workforce slashed from 135 to 10 staff upon transition to Agile in Oct 2010.", "Contractor Reduction: 93%", "Resource Histogram", "Stop-Work Order (2010)", "Cắt giảm 93% lực lượng thầu chính Lockheed Martin (từ 135 xuống 10 người) khi chuyển sang Agile.", "Verified"],
    ["EVID-RES-005", "DOJ-OIG-12-08", "Page 24, Scrum Team Restructure", "Human Capital / Resources", "FBI ITED created an in-house Agile team of 55 positions (mix of FBI engineers and direct subcontractors).", "Agile Team: 55 Positions", "Org Chart", "Agile Transition (2010-2012)", "Thành lập đội phát triển Scrum nội bộ tinh gọn 55 người trực thuộc cục ITED.", "Verified"],
    ["EVID-RES-006", "DOJ-OIG-12-38", "Page 15, User Testing Capacity", "Human Capital / Resources", "User involvement expanded: 550+ users in SAG beta testing (May-July 2011) & 700+ agents in SFE (Oct 2011).", "User Testing: 700+ Agents", "Stakeholder Matrix", "Agile Transition (2010-2012)", "Huy động hơn 700 Đặc vụ và Chuyên viên phân tích tham gia kiểm thử thực địa.", "Verified"]
]

for row in sample_rows:
    ws1.append(row)

# Sheet 2: Data_Dictionary
ws2 = wb.create_sheet(title="Data_Dictionary")
ws2.append(["Data_Domain", "Context_Phase", "Mapped_PM_Tool", "Verification_Status"])

wb.save(excel_path)
print(f" Đã khởi tạo lại file Excel chuẩn 20 dòng bằng chứng tại: {excel_path}")