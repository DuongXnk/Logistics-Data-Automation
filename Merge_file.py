import pandas as pd
import glob
import os

# 1. Khai báo đường dẫn đến thư mục chứa các file Excel cần gộp
# LƯU Ý: Thay đổi đường dẫn này thành đường dẫn thực tế trên máy bạn
thu_muc_chua_file = r"E:\APP\Data Report" 

# 2. Tìm tất cả các file Excel (.xlsx) trong thư mục
danh_sach_file = glob.glob(os.path.join(thu_muc_chua_file, "*.xlsx"))

# 3. Kiểm tra xem có file nào không
if not danh_sach_file:
    print(f"Không tìm thấy file .xlsx nào trong thư mục: {thu_muc_chua_file}")
else:
    print(f"Đã tìm thấy {len(danh_sach_file)} file để gộp.")

    # 4. Khởi tạo một list trống để lưu trữ dữ liệu từ từng file
    danh_sach_dataframe = []

    # 5. Đọc và gộp dữ liệu
    for file in danh_sach_file:
        try:
            # Đọc từng file Excel vào DataFrame
            df_tam = pd.read_excel(file)
            
            # (Tùy chọn) Thêm một cột để biết dữ liệu đến từ file nào
            ten_file = os.path.basename(file)
            df_tam['Nguồn_File'] = ten_file
            
            danh_sach_dataframe.append(df_tam)
            print(f"  - Đã đọc thành công: {ten_file}")
        except Exception as e:
            print(f"  - Lỗi khi đọc file {file}: {e}")

    # 6. Gộp tất cả các DataFrame trong list thành một DataFrame duy nhất
    if danh_sach_dataframe:
        df_tong_hop = pd.concat(danh_sach_dataframe, ignore_index=True)
        
        # 7. Lưu file kết quả
        file_ket_qua = os.path.join(thu_muc_chua_file, "Bao_Cao_Tong_Hop.xlsx")
        df_tong_hop.to_excel(file_ket_qua, index=False)
        print(f"\n--- GỘP THÀNH CÔNG ---")
        print(f"File tổng hợp đã được lưu tại: {file_ket_qua}")
        print(f"Tổng số dòng dữ liệu: {len(df_tong_hop)}")