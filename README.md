# Kiểm tra và soạn thảo văn bản

Ứng dụng kiểm tra thể thức theo Nghị định 30 và Hướng dẫn 05. Hỗ trợ kiểm tra tài liệu, duyệt từng thay đổi và xuất Word. Có giao diện desktop Windows và bản web cục bộ.

## Desktop Windows

Chạy KiemTraVanBanDesktop.exe sau khi giải nén bản phát hành. Chương trình đóng gói chạy trực tiếp bằng cửa sổ Windows, không cần Python hay trình duyệt.

## Phát triển từ mã nguồn

Yêu cầu Python 3.14. Chạy các lệnh trong thư mục repo:

    python -m pip install -r requirements.txt
    python native_desktop.py
    python app.py
    python test_checker.py

Bộ kiểm tra sinh tài liệu mẫu tự động. Có thể chạy kiểm tra trên một tệp DOCX do người dùng tự chọn bằng biến môi trường KIEM_TRA_VAN_BAN_TEST_DOCX.
