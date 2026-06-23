# Cấu trúc Dữ liệu Khuyến Mại Tháng 7

## 1. Danh sách Đầu Mã Sản Phẩm Chính
Dựa trên báo cáo bán hàng, dưới đây là các đầu mã được phân nhóm:

- **Nhóm Đệm Bông (Bao gồm cả Đệm Mix):** `60`, `61`, `65`, `66`, `67` (Lưu ý: Đệm chứa chữ "rex" sẽ KHÔNG được KM)
- **Nhóm Đệm Bông Mút:** `68`, `69`
- **Nhóm Đệm Foam (Mút):** `13`, `77`, `78`, `79` (Riêng mã 78 chỉ KM nếu bắt đầu bằng 7800)
- **Nhóm Đệm Lò Xo:** `80`, `81` (Riêng mã 80 chỉ KM nếu bắt đầu bằng 8030; mã 81 chỉ KM nếu bắt đầu bằng 8175, 8176, 8138, 8171)
- **Nhóm Ga Bộ:** `91`

## 2. Bảng Quy Định Tặng Quà
*(Bạn vui lòng điền mã hàng / tên quà tặng hoặc điều kiện tương ứng vào bảng dưới đây dựa theo file ảnh)*

| Nhóm Sản Phẩm Mua | Đầu Mã | Quà Tặng Tương Ứng (Tên / Mã Hàng) | Tỷ lệ tặng | Ghi chú thêm |
| :--- | :--- | :--- | :--- | :--- |
| **Ga Bộ** (Mục 6, 7) | `91` | Ruột gối VIMATT (`920206045065`) <br> Ruột gối ALIAS (`92020604506512`) | 1 tặng 1 | (Kèm logic chứa mã TP, PI, CI, TD, TE, SD...) |
| **Đệm Bông** | `60, 61, 65, 66, 67` | [Điền quà tặng tại đây] | [Điền tỷ lệ] | [Ghi chú] |
| **Đệm Bông Mút** | `68, 69` | [Điền quà tặng tại đây] | [Điền tỷ lệ] | [Ghi chú] |
| **Đệm Foam** | `77, 78, 79` | [Điền quà tặng tại đây] | [Điền tỷ lệ] | [Ghi chú] |
| **Đệm Lò Xo** | `80, 81` | [Điền quà tặng tại đây] | [Điền tỷ lệ] | [Ghi chú] |

## 3. Mã Hàng Quà Tặng Khác (Nếu có)
*(Nếu có mã hàng quà tặng nào đặc biệt, ví dụ như Bảo vệ đệm, bộ ga phụ kiện... vui lòng bổ sung mã vào đây để code nhận diện giá <= 1000)*
- Mã KM 1: 
- Mã KM 2: 
- Mã KM 3: 

## 4. Điều kiện áp dụng
- Khuyến mại chỉ được tính và kiểm tra trên **cùng một Đơn hàng**. Một đơn hàng hợp lệ được xác định bởi: **Cùng Ngày (Cột A)** + **Cùng Số Hóa Đơn (Cột B)** + **Cùng Mã Khách Hàng (Cột J)**.
- Các sản phẩm mua và hàng khuyến mại (giá <= 1000) bắt buộc phải nằm chung một đơn hàng (thỏa mãn cả 3 điều kiện trên) mới được coi là hợp lệ để tính quota tặng quà. Việc tách đơn sẽ không được cộng dồn hạn mức.
