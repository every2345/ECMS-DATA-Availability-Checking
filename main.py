import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font

def browse_daily():
    filepath = filedialog.askopenfilename(
        title="Chọn File Daily",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    entry_daily.delete(0, tk.END)
    entry_daily.insert(0, filepath)

def browse_hourly():
    filepath = filedialog.askopenfilename(
        title="Chọn File Hourly",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    entry_hourly.delete(0, tk.END)
    entry_hourly.insert(0, filepath)

def process_and_export():
    daily_path = entry_daily.get()
    hourly_path = entry_hourly.get()

    if not daily_path or not hourly_path:
        messagebox.showwarning("Cảnh báo", "Vui lòng chọn đầy đủ 2 file Daily và Hourly.")
        return

    try:
        # ==================== 1. ĐỌC DỮ LIỆU & CACHE ====================
        df_daily = pd.read_excel(daily_path)
        points = df_daily.iloc[:, 0].dropna().unique()
        
        valid_dates = []
        for col in df_daily.columns[1:]:
            if "Total" in str(col):
                break
            valid_dates.append(col)

        xls_hourly = pd.ExcelFile(hourly_path)
        sheet_names = [str(s) for s in xls_hourly.sheet_names]
        
        hourly_cache = {}
        for date in valid_dates:
            date_str = str(date).split(' ')[0] 
            matched_sheet = next((s for s in sheet_names if s == date_str or s == str(date)), None)
            if matched_sheet:
                hourly_cache[date] = pd.read_excel(hourly_path, sheet_name=matched_sheet)
            else:
                hourly_cache[date] = None

        # ==================== 2. TÌM THIẾT BỊ INACTIVE (0:00 - 4:00) ====================
        point_morning_zero_always = {point: True for point in points}
        point_has_data_afterwards = {point: False for point in points}
        
        for date in valid_dates:
            df_hour = hourly_cache[date]
            if df_hour is None: continue
            
            hour_points = df_hour.iloc[:, 0].astype(str).values
            for point in points:
                if str(point) in hour_points:
                    row_idx = df_hour.iloc[:, 0].astype(str) == str(point)
                    # Lấy giới hạn 24 cột giờ (cột 1 đến 24), loại bỏ null để không đếm sai
                    row_data = pd.to_numeric(df_hour[row_idx].iloc[0, 1:25], errors='coerce').dropna().values
                    
                    if len(row_data) >= 5:
                        if np.any(row_data[:5] != 0):
                            point_morning_zero_always[point] = False
                        if np.any(row_data[5:] != 0):
                            point_has_data_afterwards[point] = True

        inactive_candidates = set([
            p for p in points if point_morning_zero_always[p] and point_has_data_afterwards[p]
        ])
        inactive_devices_list = sorted(list(inactive_candidates))

        # ==================== 3. ĐÁNH GIÁ TRẠNG THÁI & TÍNH RATIO ====================
        df_result = pd.DataFrame({"Point Name": points})
        
        # Biến lưu trữ lịch sử trạng thái và biến đếm giờ để tính Ratio chính xác
        point_status_history = {p: set() for p in points}
        point_total_eval = {p: 0 for p in points}
        point_total_nonzero = {p: 0 for p in points}
        point_ratio = {}

        for date in valid_dates:
            df_hour = hourly_cache[date]
            if df_hour is None:
                df_result[date] = ""
                continue
            
            hour_points = df_hour.iloc[:, 0].astype(str).values 
            status_list = []
            
            for point in points:
                if str(point) in hour_points:
                    row_idx = df_hour.iloc[:, 0].astype(str) == str(point)
                    raw_row_data = df_hour[row_idx].iloc[0, 1:25] 
                    
                    # Cắt bỏ 5 tiếng rạng sáng nếu thiết bị thuộc nhóm inactive
                    if point in inactive_candidates and len(raw_row_data.dropna()) > 5:
                        eval_row = raw_row_data.iloc[5:]
                    else:
                        eval_row = raw_row_data
                    
                    # QUAN TRỌNG: Loại bỏ hoàn toàn các cột NULL bằng dropna()
                    eval_numeric = pd.to_numeric(eval_row, errors='coerce').dropna().values
                    
                    if len(eval_numeric) > 0:
                        point_total_eval[point] += len(eval_numeric)
                        point_total_nonzero[point] += np.count_nonzero(eval_numeric)
                        
                        if np.all(eval_numeric == 0): 
                            status = "No data"
                        elif np.all(eval_numeric != 0): 
                            status = "Normal"
                        else: 
                            status = "Warning"
                    else:
                        status = "No data"
                else:
                    status = "No data" # Nếu thiết bị biến mất khỏi file, tính là mất kết nối
                    
                status_list.append(status)
                point_status_history[point].add(status)
                
            df_result[date] = status_list

        # ==================== 4. PHÂN LOẠI DANH SÁCH CHI TIẾT (DETAIL) ====================
        no_data_list = []
        warning_list = []
        normal_list = []
        
        for point in points:
            statuses = point_status_history[point]
            
            # Tính Ratio với công thức đã bỏ Null
            t_eval = point_total_eval[point]
            t_nonzero = point_total_nonzero[point]
            ratio = int(round((t_nonzero / t_eval * 100))) if t_eval > 0 else 0

            # Không cho Warning lên 100%
            if "Warning" in statuses and ratio == 100:
                ratio = 99

            point_ratio[point] = ratio

            if "No data" in statuses:
                no_data_list.append((point, ratio))

            elif "Warning" in statuses:
                warning_list.append((point, ratio))

            else:
                normal_list.append(point)
                
        # Sắp xếp danh sách theo tỷ lệ % từ cao xuống thấp (-x[1]), nếu bằng nhau xếp theo tên chữ cái (x[0])
        no_data_list.sort(key=lambda x: (-x[1], x[0]))
        warning_list.sort(key=lambda x: (-x[1], x[0]))
        normal_list.sort() # Normal chỉ có tên thiết bị nên sắp theo A-Z

        # ==================== 5. CHUẨN BỊ DỮ LIỆU SHEET DETAIL ====================
        max_len = max(len(inactive_devices_list), len(no_data_list), len(warning_list), len(normal_list))
        if max_len == 0: max_len = 1 

        col_A = [i+1 for i in range(len(inactive_devices_list))] + [""] * (max_len - len(inactive_devices_list))
        col_B = inactive_devices_list + [""] * (max_len - len(inactive_devices_list))
        col_D = [item[0] for item in no_data_list] + [""] * (max_len - len(no_data_list))
        col_E = [item[1] for item in no_data_list] + [""] * (max_len - len(no_data_list))
        col_H = [item[0] for item in warning_list] + [""] * (max_len - len(warning_list))
        col_I = [item[1] for item in warning_list] + [""] * (max_len - len(warning_list))
        col_L = normal_list + [""] * (max_len - len(normal_list))
        empty_col = [""] * max_len

        df_detail = pd.DataFrame({
            "A": col_A, "B": col_B, "C": empty_col,
            "D": col_D, "E": col_E, "F": empty_col, "G": empty_col,
            "H": col_H, "I": col_I, "J": empty_col, "K": empty_col,
            "L": col_L, "M": empty_col
        })

        summary_rows = []

        # ==================== Xác định khoảng thời gian có dữ liệu ====================

        valid_data_dates = []

        for date in valid_dates:
            # Kiểm tra cột ngày trong Sheet1
            col = df_result[date]

            # Nếu còn ít nhất một thiết bị có trạng thái thì coi là ngày có dữ liệu
            if col.astype(str).str.strip().ne("").any():
                valid_data_dates.append(date)

        if valid_data_dates:
            period = f"{valid_data_dates[0]}  ~  {valid_data_dates[-1]}"
        else:
            period = ""

        for idx, point in enumerate(points, start=1):

            no_data = (df_result.loc[df_result["Point Name"] == point]
                       .iloc[:,1:] == "No data").sum(axis=1).values[0]

            warning = (df_result.loc[df_result["Point Name"] == point]
                       .iloc[:,1:] == "Warning").sum(axis=1).values[0]

            normal = (df_result.loc[df_result["Point Name"] == point]
                      .iloc[:,1:] == "Normal").sum(axis=1).values[0]

            ratio = point_ratio.get(point,0)

            if ratio < 80:
                result = "Bad"
            elif ratio < 95:
                result = "Medium"
            else:
                result = "Good"

            summary_rows.append([
                idx,
                point,
                "",
                no_data,
                warning,
                normal,
                ratio,
                result
            ])

        df_summary = pd.DataFrame(
            summary_rows,
            columns=[
                "No",
                "Meter Name",
                "Description",
                "No Data",
                "Warning",
                "Normal",
                "Data Availability (%)",
                "Result"
            ]
        )

        # ================= Sắp xếp Summary =================

        # Thứ tự ưu tiên
        result_order = {
            "Bad": 0,
            "Medium": 1,
            "Good": 2
        }

        df_summary["SortOrder"] = df_summary["Result"].map(result_order)

        # Sắp xếp:
        # 1. Result (Bad -> Medium -> Good)
        # 2. Data Availability tăng dần trong từng nhóm
        # 3. Meter Name theo alphabet nếu bằng nhau

        df_summary = df_summary.sort_values(
            by=["SortOrder", "Data Availability (%)", "Meter Name"],
            ascending=[True, True, True]
        )

        # Đánh lại STT
        df_summary["No"] = range(1, len(df_summary) + 1)

        # Xóa cột phụ
        df_summary.drop(columns=["SortOrder"], inplace=True)


        # ==================== 6. XUẤT FILE & FORMAT ====================
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Lưu file kết quả Excel",
            initialfile="KetQua_DanhGia_DotinCay_Dulieu.xlsx"
        )
        
        if save_path:
            with pd.ExcelWriter(save_path, engine='openpyxl') as writer:

                df_summary.to_excel(
                    writer,
                    sheet_name="Summary",
                    index=False,
                    header=False,
                    startrow=4
                )

                df_result.to_excel(
                    writer,
                    sheet_name="Sheet1",
                    index=False
                )

                df_detail.to_excel(
                    writer,
                    sheet_name="Detail",
                    index=False,
                    header=False,
                    startrow=1
                )
            wb = load_workbook(save_path)
            ws = wb["Summary"]

            # ===== Title =====
            ws.merge_cells("B1:H1")
            ws["B1"] = "Đánh giá tính ổn định hệ thống ECMS"
            ws["B1"].font = Font(size=18, bold=True)
            ws["B1"].alignment = Alignment(horizontal="center")

            # ===== Period =====
            ws["B2"] = "Period:"
            ws["C2"] = period

            # ===== Header =====
            headers = [
                "No",
                "Meter Name",
                "Description",
                "No Data",
                "Warning",
                "Normal",
                "Data Availability (%)",
                "Result"
            ]

            for col, text in zip("ABCDEFGH", headers):
                cell = ws[f"{col}4"]
                cell.value = text
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")

            # ===== Color =====
            fill_red = PatternFill("solid", fgColor="FF0000")
            fill_yellow = PatternFill("solid", fgColor="FFFF00")
            fill_green = PatternFill("solid", fgColor="92D050")

            ws["D4"].fill = fill_red
            ws["E4"].fill = fill_yellow
            ws["F4"].fill = fill_green

            # ===== Width =====
            widths = {
                "A":8,
                "B":28,
                "C":40,
                "D":12,
                "E":12,
                "F":12,
                "G":18,
                "H":15
            }

            for c,w in widths.items():
                ws.column_dimensions[c].width = w

            for r in range(5, ws.max_row+1):
                value = ws[f"H{r}"].value

                if value == "Bad":
                    ws[f"H{r}"].fill = fill_red

                elif value == "Medium":
                    ws[f"H{r}"].fill = fill_yellow

                elif value == "Good":
                    ws[f"H{r}"].fill = fill_green

                for c in "ABCDEFGH":
                    ws[f"{c}{r}"].alignment = Alignment(horizontal="center")     
                    
            # --- Format Sheet 1 ---
            ws1 = wb['Sheet1']
            fill_green = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
            fill_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            fill_red = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            
            for row in ws1.iter_rows(min_row=2, min_col=2): 
                for cell in row:
                    if cell.value == "Normal": cell.fill = fill_green
                    elif cell.value == "Warning": cell.fill = fill_yellow
                    elif cell.value == "No data": cell.fill = fill_red

            # --- Format Sheet Detail ---
            ws_detail = wb['Detail']
            
            ws_detail['A1'] = "Stt"
            ws_detail['B1'] = "The device was inactive during the given time period (0:00 AM - 4:00 AM)."
            ws_detail['D1'] = "Device have no data"
            ws_detail['E1'] = "Data Availability (%)"
            ws_detail['F1'] = len(no_data_list)
            ws_detail['H1'] = "Device have warning"
            ws_detail['I1'] = "Data Availability (%)"
            ws_detail['J1'] = len(warning_list)
            ws_detail['L1'] = "Device have normal"
            ws_detail['M1'] = len(normal_list)

            ws_detail['A1'].fill = fill_yellow
            ws_detail['B1'].fill = fill_yellow
            ws_detail['D1'].fill = fill_red
            ws_detail['E1'].fill = fill_red
            ws_detail['H1'].fill = fill_yellow
            ws_detail['I1'].fill = fill_yellow
            ws_detail['L1'].fill = fill_green

            align_center = Alignment(horizontal="center", vertical="center")
            bold_font = Font(bold=True)
            for col in ['A', 'B', 'D', 'E', 'F', 'H', 'I', 'J', 'L', 'M']:
                ws_detail[f'{col}1'].alignment = align_center
            ws_detail['F1'].font = bold_font
            ws_detail['J1'].font = bold_font
            ws_detail['M1'].font = bold_font

            ws_detail.column_dimensions['A'].width = 8
            ws_detail.column_dimensions['B'].width = 75
            ws_detail.column_dimensions['C'].width = 3
            ws_detail.column_dimensions['D'].width = 30
            ws_detail.column_dimensions['E'].width = 18
            ws_detail.column_dimensions['F'].width = 5
            ws_detail.column_dimensions['G'].width = 3
            ws_detail.column_dimensions['H'].width = 30
            ws_detail.column_dimensions['I'].width = 18
            ws_detail.column_dimensions['J'].width = 5
            ws_detail.column_dimensions['K'].width = 3
            ws_detail.column_dimensions['L'].width = 30
            ws_detail.column_dimensions['M'].width = 5
            
            wb.save(save_path)
            messagebox.showinfo("Thành công", f"Đã xuất file 2 sheet thành công tại:\n{save_path}")

    except Exception as e:
        messagebox.showerror("Lỗi xử lý", f"Đã xảy ra lỗi:\n{str(e)}")

# ================= Thiết lập giao diện Tkinter =================
root = tk.Tk()
root.title("Công cụ Đánh giá Ổn định Điện năng")
root.geometry("600x220")

frame_daily = tk.Frame(root)
frame_daily.pack(pady=10, padx=10, fill="x")
tk.Label(frame_daily, text="File Daily", width=38, anchor="w").pack(side="left")
entry_daily = tk.Entry(frame_daily)
entry_daily.pack(side="left", fill="x", expand=True, padx=5)
tk.Button(frame_daily, text="Duyệt...", command=browse_daily, width=8).pack(side="right")

frame_hourly = tk.Frame(root)
frame_hourly.pack(pady=10, padx=10, fill="x")
tk.Label(frame_hourly, text="File Hourly", width=38, anchor="w").pack(side="left")
entry_hourly = tk.Entry(frame_hourly)
entry_hourly.pack(side="left", fill="x", expand=True, padx=5)
tk.Button(frame_hourly, text="Duyệt...", command=browse_hourly, width=8).pack(side="right")

tk.Button(
    root, 
    text="Chạy Thuật Toán & Xuất Kết Quả", 
    command=process_and_export, 
    bg="#2e8b57", 
    fg="white", 
    font=("Arial", 11, "bold")
).pack(pady=20)

root.mainloop()
