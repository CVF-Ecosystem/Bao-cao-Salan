# Báo cáo sà lan

**Sà lan nào đã nhận bao nhiêu container, và có thể xuất xác nhận cho những container nào?** SA LAN AUTO là ứng dụng chạy trên Windows để điều độ viên đối chiếu thư yêu cầu với bảng Excel xuất từ VTOS, duyệt danh sách và lập chứng từ theo sà lan.

## Từ thư yêu cầu đến bộ xác nhận

```mermaid
flowchart TD
    A("Chọn thư yêu cầu và bảng xuất sà lan từ VTOS")
    B("Đối chiếu container của lô hàng")
    C("Kế hoạch trong thư<br/>Sà lan nào, bao nhiêu container?")
    D("Ghi nhận trong VTOS<br/>Container nào xuất cho sà lan nào?")
    E("Điều kiện xuất<br/>Số container, sà lan và chuyến có khớp?")
    F("Xem trước theo từng sà lan<br/>Kế hoạch · Đã ghi nhận · Còn lại")
    G("Đủ căn cứ<br/>Duyệt và xuất bộ xác nhận")
    H("Cần kiểm tra<br/>Xem lý do và đối chiếu lại nguồn")
    A --> B
    B --> C & D & E
    C & D & E --> F
    F --> G & H
    classDef source fill:#eef2f6,stroke:#94a3b8,color:#142638
    classDef step fill:#e2f3ef,stroke:#008e83,color:#123b37
    classDef branch fill:#edf3fc,stroke:#638bc4,color:#172e4c
    classDef check fill:#fff5df,stroke:#bc9342,color:#533e18
    class A source
    class B,F,G step
    class C,D,E branch
    class H check
```

## Đọc kết quả qua một ví dụ

Thư yêu cầu giao **18 container cho ba sà lan**. Bảng xuất sà lan VTOS ở thời điểm đối chiếu mới ghi nhận 12 container. Trong ví dụ minh họa dưới đây, cả 12 đều thuộc sà lan A.

| Sà lan | Kế hoạch trong thư | Đã ghi nhận xuất trong VTOS | Còn theo kế hoạch |
|---|---:|---:|---:|
| A | 12 | 12 | 0 |
| B | 4 | 0 | 4 |
| C | 2 | 0 | 2 |
| **Tổng** | **18** | **12** | **6** |

Khi 12 dòng của sà lan A khớp các điều kiện đối chiếu, chọn **Xuất xác nhận (12 container)**. Hai sà lan còn lại vẫn hiện trong kế hoạch. Chọn **Xem danh sách** để lấy sáu số container chưa xuất hiện trong bảng VTOS này. Muốn biết chúng còn ở bãi hay đã phát sinh ở nơi khác, cần tra thêm dữ liệu tương ứng.

Nếu thư **chỉ đích danh** container cho một sà lan, chứng từ phải theo đúng chỉ định đó. Nếu thư **cho phép chia chung**, ứng dụng căn cứ sà lan thực nhận ghi trên từng dòng xuất VTOS. Khi một lệnh có nhiều sà lan hoặc booking, chứng từ được tách theo từng nhóm sà lan và booking.

### Hai loại chiều dễ nhầm

| Ký hiệu | Cách đọc |
|---|---|
| `2642S / 2642N` | Hai lượt của tàu. **S** là lượt hướng Nam, ví dụ Hải Phòng vào TP.HCM. **N** là lượt hướng Bắc. Khi thư dùng tiền tố chuyến của hãng, ứng dụng đối chiếu theo quy ước đã cấu hình cho đúng tàu và giữ nguyên hậu tố S/N. |
| `Vào / Ra` | Chiều di chuyển của **container tại bãi**. Trong ví dụ giao từ bãi xuống sà lan, VTOS ghi **Ra**. |

## Thao tác trên Windows

Các bước sau áp dụng cho máy đã có **bộ mã nguồn SA LAN AUTO**. Kho GitHub hiện cung cấp tài liệu giới thiệu và hướng dẫn sử dụng.

1. Mở `CHAY_THU_BANG_PYTHON.bat`. Chọn bảng Excel VTOS và thư yêu cầu của cùng lô. Ứng dụng đọc thư Outlook `.msg` và thư `.eml`.
2. Chọn **Phân tích và xem trước**. Xem **Tổng quan** để biết số phân bổ cho từng sà lan, **Container** để đọc từng dòng, hoặc **Chi tiết** để tìm nguyên nhân khi chưa thể xuất.
3. Nếu cần chỉnh, chọn **Mở Excel xem trước**, sửa và lưu tệp, đóng Excel rồi chọn **Nạp lại sau khi sửa**. Kiểm tra số container đang duyệt trước khi xác nhận.
4. Chọn **Xuất xác nhận**. Bộ kết quả trong `OUTPUT` gồm báo cáo tổng hợp Excel (01), xác nhận sà lan Excel (02), nội dung thư trả lời dạng văn bản (03) và HTML (04). Nếu lần xử lý bị chặn, bộ đã xác nhận trước đó vẫn được giữ.

Tệp đính kèm trong thư có thể chứa danh sách container dạng `.xlsx`, `.xlsm`, `.csv` hoặc `.txt`. Với bảng `.xls` cũ, lưu lại thành `.xlsx` trước khi đính kèm.

<details>
<summary>Chạy tự động, kiểm thử và bảo trì mã nguồn</summary>

Khi chạy `CHAY_SCRIPT_KHONG_GIAO_DIEN.bat`, đặt một bảng Excel VTOS vào `INPUT`. Có thể thêm tối đa một thư và một tệp yêu cầu bổ sung cho cùng lô. Chương trình dừng nếu có nhiều tệp cùng loại và trả trạng thái ở dòng cuối.

| Mã thoát | Trạng thái | Ý nghĩa |
|---:|---|---|
| 0 | `SALAN_STATUS=DA_XUAT` | Đã xuất bộ xác nhận. |
| 2 | `SALAN_STATUS=CAN_DUYET` | Đã tạo bản kiểm tra. Cần duyệt trước khi xuất. |
| 1 | `SALAN_STATUS=LOI` | Xử lý thất bại. Xem thông báo của lần chạy. |

Giao diện khởi động từ `SA_LAN_MR_AN.pyw`. Quy trình xử lý nằm trong `salan/pipeline.py`, quy tắc lọc và kiểm tra trong `salan/filtering.py` và `salan/validation.py`, mẫu chứng từ trong `salan/exporters/`. Khi đổi thư mục làm việc, dùng `config.set_base_dir(...)`. Khai báo trường yêu cầu mới trong `salan/models.py`.

Chạy `CHAY_TEST.bat` trước và sau khi sửa mã. Chỉ cập nhật kết quả kiểm thử chuẩn bằng `SALAN_UPDATE_GOLDEN=1` khi thay đổi nghiệp vụ hoặc mẫu chứng từ có chủ đích, rồi kiểm tra phần chênh lệch trong `tests/golden/`. Hướng dẫn đóng gói ở `HUONG_DAN_TAO_EXE.txt`.

</details>
