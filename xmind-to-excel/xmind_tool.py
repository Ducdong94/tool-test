import zipfile
import json
import pandas as pd
import os
import glob
from openpyxl import load_workbook
from openpyxl.styles import Border, Side, Alignment

INPUT_FOLDER = "xmind"
OUTPUT_FOLDER = "excel"

def format_excel_file(file_path):
    wb = load_workbook(file_path)
    for sheet in wb.worksheets:
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                             top=Side(style='thin'), bottom=Side(style='thin'))
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, min_col=1, max_col=sheet.max_column):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(wrap_text=True, vertical='top')
        for col in sheet.columns:
            column = col[0].column_letter
            sheet.column_dimensions[column].width = 30
    wb.save(file_path)

def process_xmind_to_testcases(input_file):
    data = None
    try:
        with zipfile.ZipFile(input_file, 'r') as z:
            with z.open('content.json') as f:
                data = json.load(f)
    except Exception as e:
        print(f"   ❌ Lỗi đọc nội dung: {e}")
        return []

    root_topic = data[0]['rootTopic']
    all_test_cases = []
    pinned_step = None
    first_topic_name = None

    def walk(topic, current_path):
        nonlocal pinned_step, first_topic_name
        title = str(topic.get('title', '')).strip()
        
        # Bỏ qua hoàn toàn topic Môi trường
        if title.lower() == "môi trường":
            return
            
        new_path = current_path + [title]
        children = topic.get('children', {}).get('attached', [])
        
        if children:
            is_parent_of_leaves = all(not child.get('children', {}).get('attached', []) for child in children)

            if is_parent_of_leaves:
                name_parts = new_path[1:]
                
                # Tạo nội dung lá
                expected_combined = "\n".join([str(child.get('title', '')).strip() for child in children])
                
                original_topic_name = name_parts[0] if len(name_parts) > 0 else ""
                
                # Ghim nội dung của subtopic thứ 2 tính từ cuối (cha của leaf)
                if pinned_step is None and len(name_parts) > 0:
                    first_topic_name = original_topic_name
                    pinned_content = name_parts[-1]
                    
                    # Xóa chữ 'Kiểm tra ' ở đầu nội dung topic được ghim
                    if pinned_content.lower().startswith("kiểm tra "):
                        pinned_content = pinned_content[9:].strip()
                        if pinned_content:
                            pinned_content = pinned_content[0].upper() + pinned_content[1:]
                            
                    pinned_step = pinned_content
                    
                is_first_topic = (original_topic_name == first_topic_name)

                if len(name_parts) > 1:
                    name_value = "".join([f"[{p}]" for p in name_parts[:-1]]) + name_parts[-1]
                else:
                    name_value = name_parts[0]
                
                current_steps = name_parts.copy()
                
                # Yêu cầu: Loại bỏ một số nội dung trong step và thêm prefix vào bước sau đó
                processed_steps = []
                prefix_to_add = None
                field_name_for_validation = None
                drop_next_step = False
                
                for step in current_steps:
                    lower_step = step.strip().lower()
                    
                    if lower_step == "kiểm tra chức năng":
                        drop_next_step = True
                        continue
                        
                    if drop_next_step:
                        drop_next_step = False
                        continue
                        
                    if lower_step == "kiểm tra phân quyền":
                        continue
                    
                    if lower_step == "kiểm tra giao diện":
                        prefix_to_add = "Tại "
                        continue
                    elif lower_step == "kiểm tra validate các trường":
                        field_name_for_validation = "PENDING"
                        continue
                        
                    if field_name_for_validation == "PENDING":
                        field_name_for_validation = step
                        continue
                    elif field_name_for_validation:
                        step_lower_first = f"{step[0].lower()}{step[1:]}" if len(step) > 0 else ""
                        step = f"Tại trường {field_name_for_validation}, {step_lower_first}"
                        field_name_for_validation = None
                    elif prefix_to_add:
                        step_lower_first = f"{step[0].lower()}{step[1:]}" if len(step) > 0 else ""
                        step = f"{prefix_to_add}{step_lower_first}"
                        prefix_to_add = None
                        
                    processed_steps.append(step)

                if field_name_for_validation and field_name_for_validation != "PENDING":
                    processed_steps.append(f"Tại trường {field_name_for_validation}")
                
                current_steps = processed_steps

                # Nếu đang ở các ô (topic) khác, và step được ghim chưa có trong luồng, thêm nó vào đầu
                if not is_first_topic:
                    if pinned_step and pinned_step not in current_steps:
                        current_steps.insert(0, pinned_step)
                        
                step_combined = "\n".join([f"{i+1}. {p}" for i, p in enumerate(current_steps)])
                
                all_test_cases.append({
                    "Name": name_value,
                    "Test Script (Step-by-Step) - Step": step_combined,
                    "Test Script (Step-by-Step) - Expected Result": expected_combined,
                    # Các cột khác để trống
                })
                return
            for child in children:
                walk(child, new_path)

    walk(root_topic, [])
    return all_test_cases

def run_tool():
    print("="*50)
    print("🚀 XMIND TO EXCEL CONVERTER - STARTING...")
    print("="*50)

    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
        print(f"📂 Đã tạo thư mục đầu ra: {OUTPUT_FOLDER}")

    xmind_files = glob.glob(os.path.join(INPUT_FOLDER, "*.xmind"))
    if not xmind_files:
        print(f"⚠️ Cảnh báo: Không tìm thấy file .xmind nào trong thư mục '{INPUT_FOLDER}'!")
        return

    columns_order = ["Name", "Status", "Precondition", "Objective", "Folder", "Priority", 
                     "Component", "Labels", "Owner", "Estimated Time", "Coverage (Issues)", 
                     "Coverage (Pages)", "Test Script (Step-by-Step) - Step", 
                     "Test Script (Step-by-Step) - Test Data", 
                     "Test Script (Step-by-Step) - Expected Result", 
                     "Test Script (Plain Text)", "Test Script (BDD)"]

    for file_path in xmind_files:
        fname = os.path.basename(file_path)
        print(f"📄 Đang xử lý: {fname}...")
        results = process_xmind_to_testcases(file_path)
        
        if results:
            output_excel = os.path.join(OUTPUT_FOLDER, f"{os.path.splitext(fname)[0]}.xlsx")
            df = pd.DataFrame(results, columns=columns_order)
            df.to_excel(output_excel, index=False)
            format_excel_file(output_excel)
            print(f"   ✅ Thành công -> {output_excel} ({len(results)} dòng)")
        else:
            print(f"   ℹ️ Bỏ qua: File không có cấu trúc phù hợp.")

    print("\n" + "="*50)
    print("✨ TẤT CẢ ĐÃ HOÀN THÀNH!")
    print("="*50)

if __name__ == "__main__":
    try:
        run_tool()
    except Exception as e:
        print(f"\n❌ LỖI HỆ THỐNG: {e}")
    finally:
        input("\nNhấn phím Enter để thoát...")