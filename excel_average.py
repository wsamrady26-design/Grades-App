import tkinter as tk
from tkinter import filedialog, messagebox
import traceback

try:
    import openpyxl
except ImportError:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "مكتبة ناقصة",
        "يرجى تثبيت مكتبة openpyxl أولاً بكتابة الأمر:\npip install openpyxl",
    )
    exit()


def normalize_arabic(text):
    if not text:
        return ""
    text = str(text).strip()
    text = text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    return text


def process_grades_and_transfer():
    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="اختر ملف الإكسل الخاص برصد الدرجات",
        filetypes=(("Excel Files", "*.xlsx *.xlsm"), ("All Files", "*.*")),
    )

    if not file_path:
        return

    try:
        wb = openpyxl.load_workbook(file_path)

        months_target_cols = {
            "سبتمبر": 3,
            "اكتوبر": 7,
            "نوفمبر": 11,
            "ديسمبر": 15,
        }

        monthly_averages = {}
        processed_sheets = []

        # 1. حساب المتوسطات داخل كل ورقة شهر
        for sheet_name in wb.sheetnames:
            norm_name = normalize_arabic(sheet_name)
            matched_month = None

            for m in months_target_cols.keys():
                if m in norm_name and "المتوسطات" not in norm_name:
                    matched_month = m
                    break

            if not matched_month:
                continue

            sheet = wb[sheet_name]
            avg_start_col = None

            # البحث في الصفين 5 و 6 عن كلمة "المتوسط"
            for r_search in range(5, 7):
                for col in range(1, sheet.max_column + 1):
                    cell_value = normalize_arabic(
                        sheet.cell(row=r_search, column=col).value
                    )
                    if "المتوسط" in cell_value:
                        avg_start_col = col
                        break
                if avg_start_col:
                    break

            if avg_start_col is None:
                continue

            monthly_averages[matched_month] = {}
            first_grade_col = 3

            for row in range(9, 59):
                student_name = sheet.cell(row=row, column=2).value
                row_avgs = []

                for offset in range(4):
                    values = []
                    for c in range(first_grade_col + offset, avg_start_col, 4):
                        val = sheet.cell(row=row, column=c).value
                        if isinstance(val, (int, float)):
                            values.append(val)

                    target_cell = sheet.cell(
                        row=row, column=avg_start_col + offset
                    )

                    if values:
                        avg = round(sum(values) / len(values), 2)
                        target_cell.value = avg
                        row_avgs.append(avg)
                    else:
                        if student_name is None:
                            target_cell.value = None
                        row_avgs.append(None)

                monthly_averages[matched_month][row] = row_avgs

            processed_sheets.append(sheet_name)

        # 2. نقل المتوسطات إلى ورقة "المتوسطات"
        summary_sheet_name = None
        for name in wb.sheetnames:
            if "المتوسطات" in normalize_arabic(name):
                summary_sheet_name = name
                break

        if summary_sheet_name and monthly_averages:
            summary_sheet = wb[summary_sheet_name]

            for row in range(9, 59):
                student_name = summary_sheet.cell(row=row, column=2).value

                # نقل درجات كل شهر
                for month_key, start_col in months_target_cols.items():
                    if (
                        month_key in monthly_averages
                        and row in monthly_averages[month_key]
                    ):
                        avgs = monthly_averages[month_key][row]
                        for offset in range(4):
                            val = avgs[offset]
                            dest_cell = summary_sheet.cell(
                                row=row, column=start_col + offset
                            )
                            if val is not None:
                                dest_cell.value = val
                            elif student_name is None:
                                dest_cell.value = None

                # حساب "إجمالي متوسطات الشهور" في الأعمدة S(19), T(20), U(21), V(22)
                total_months_avgs = []
                for offset in range(4):
                    month_vals = []
                    for month_key in months_target_cols.keys():
                        if (
                            month_key in monthly_averages
                            and row in monthly_averages[month_key]
                        ):
                            val = monthly_averages[month_key][row][offset]
                            if isinstance(val, (int, float)):
                                month_vals.append(val)

                    total_avg_cell = summary_sheet.cell(
                        row=row, column=19 + offset
                    )
                    if month_vals:
                        avg_val = round(sum(month_vals) / len(month_vals), 2)
                        total_avg_cell.value = avg_val
                        total_months_avgs.append(avg_val)
                    else:
                        if student_name is None:
                            total_avg_cell.value = None

                # حساب "متوسط الشهرين" في العمود Y (25) من W (23) و X (24)
                exam1 = summary_sheet.cell(row=row, column=23).value
                exam2 = summary_sheet.cell(row=row, column=24).value
                exams = []
                if isinstance(exam1, (int, float)):
                    exams.append(exam1)
                if isinstance(exam2, (int, float)):
                    exams.append(exam2)

                two_months_avg_cell = summary_sheet.cell(row=row, column=25)
                two_months_avg = None
                if exams:
                    two_months_avg = round(sum(exams) / len(exams), 2)
                    two_months_avg_cell.value = two_months_avg
                elif student_name is None:
                    two_months_avg_cell.value = None

                # حساب "المجموع" النهائي (40 درجة) في العمود Z (26)
                final_total_cell = summary_sheet.cell(row=row, column=26)
                if total_months_avgs or two_months_avg is not None:
                    total_sum = sum(total_months_avgs) + (
                        two_months_avg if two_months_avg is not None else 0
                    )
                    final_total_cell.value = round(total_sum, 2)
                elif student_name is None:
                    final_total_cell.value = None

        if processed_sheets:
            wb.save(file_path)
            msg = f"تم حساب المتوسطات بنجاح في الأوراق:\n{' ، '.join(processed_sheets)}\n\n"
            if summary_sheet_name:
                msg += f"وتم تحديث ورقة '{summary_sheet_name}' وحساب متوسط الشهرين والمجموع (40 درجة)!"
            messagebox.showinfo("تم بنجاح", msg)
        else:
            messagebox.showwarning(
                "تنبيه", "لم يتم العثور على أوراق الشهور المطلوبة في الملف!"
            )

    except PermissionError:
        messagebox.showerror(
            "خطأ في الحفظ",
            "يرجى إغلاق ملف الإكسل أولاً من جهازك ثم إعادة المحاولة.",
        )
    except Exception as e:
        messagebox.showerror(
            "حدث خطأ", f"تفاصيل الخطأ:\n{traceback.format_exc()}"
        )


if __name__ == "__main__":
    process_grades_and_transfer()
