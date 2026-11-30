"""Lời thoại theo từng slide, gắn với các mục hiện trên màn hình (số thứ tự lấy từ onscreen.py).

Mỗi slide: (người nói, số slide, thời gian, [(các mục trên màn hình, lời thoại)], thao tác, câu chuyển giao)
Các mục phải phủ hết những gì xuất hiện trên slide, theo đúng thứ tự (make_script.py kiểm tra).
"""

A, K, T = "A", "K", "T"

SLIDES = [
    (A, 1, "0:00 – 0:30", [
        ((1, 2, 3), "Kính chào thầy và các bạn. Đây là phần trình bày cuối kỳ của nhóm N05_G05: SecureSign Cloud, thuộc đề tài "
                    "Chữ ký số trong thực tế: RSA và ECC, vai trò của hàm băm và đảm bảo chống chối bỏ."),
        ((4,), "Hình bên phải tóm tắt cả đề tài: một file PDF, giá trị băm SHA-256 của nó, và con dấu xác nhận chữ ký."),
        ((5, 6, 7), "Nhóm gồm ba thành viên: em là Vân Anh, bạn Quốc Khánh và bạn Thanh Tú."),
        ((8,), "Đề tài được thực hiện dưới sự hướng dẫn của thầy Huỳnh Ngọc Tú. Ở giữa kỳ nhóm đã phân tích lý thuyết; hôm nay là phần thực hành."),
    ], ["Mở sẵn slide ở chế độ trình chiếu. Các khối tự hiện lần lượt; nói theo đúng thứ tự xuất hiện."], None),

    (A, 2, "0:30 – 1:15", [
        ((1, 2), "Vì sao nhóm làm dự án này? Câu tiêu đề tóm tắt kết luận giữa kỳ: toán học thì ổn, cái hỏng là cách cài đặt."),
        ((3, 4, 5), "Một chữ ký số tốt phải đảm bảo ba tính chất: toàn vẹn, sửa bất kỳ chỗ nào trong PDF là bị phát hiện; "
                    "xác thực, chứng minh được ai đã ký; và chống chối bỏ, người ký không thể chối là mình đã ký."),
        ((6,), "Thực tế, những lần chữ ký số bị phá đều do cách cài đặt, không phải do RSA hay ECC."),
        ((7,), "Năm 2010, Sony lộ khóa ký của máy PS3 chỉ vì dùng lại số ngẫu nhiên k của ECDSA."),
        ((8,), "RSA \"sách giáo khoa\" không có padding thì nhân hai chữ ký với nhau là ra chữ ký giả cho một con số mới."),
        ((9,), "Và nhật ký lưu trong database thì ai quản lý database cũng có thể viết lại lịch sử. "
               "Mục tiêu của nhóm là xây một hệ thống cài đặt đúng và chỉ ra nó chặn từng kiểu tấn công này như thế nào."),
    ], [], None),

    (A, 3, "1:15 – 2:05", [
        ((1, 2), "Đây là SecureSign Cloud, hệ thống nhóm xây dựng, gồm ba tầng."),
        ((3,), "Tầng đầu là trình duyệt: người dùng tạo khóa RSA-PSS hoặc ECDSA ngay trên máy mình; khóa riêng được mã hóa bằng PBKDF2 và AES-256-GCM, "
               "và việc ký giá trị băm SHA-256 của PDF cũng diễn ra ngay trong trình duyệt."),
        ((4,), "Tầng giữa là máy chủ FastAPI: mỗi khóa phải qua bước chứng minh sở hữu, máy chủ kiểm tra lại mọi chữ ký, "
               "và tài khoản được bảo vệ bằng Argon2id, CSRF token, giới hạn đăng nhập và Content Security Policy."),
        ((5,), "Tầng cuối lưu khóa công khai, tài liệu, nhật ký, và đặc biệt là các biên nhận có chữ ký nối thành chuỗi băm."),
        ((6, 7, 8, 9), "Vài con số: không có khóa riêng nào nằm trên máy chủ; hai thuật toán RSA-PSS và ECDSA P-256; "
                       "310 nghìn vòng PBKDF2 cho mỗi file khóa; và 21 test tự động đều chạy qua."),
    ], ["Chỉ tay theo thứ tự Browser → FastAPI server → Evidence store khi mũi tên hiện ra."], None),

    (A, 4, "2:05 – 3:00", [
        ((1, 2), "Đề tài là RSA và ECC, nên hệ thống hỗ trợ cả hai, và cả hai cùng ký giá trị băm SHA-256."),
        ((3, 4, 5), "Bên trái là kích thước chữ ký trên cùng một file PDF: RSA-PSS 2048 bit là 256 byte, còn ECDSA P-256 chỉ khoảng 72 byte."),
        ((6,), "Tức là chữ ký ECDSA nhỏ hơn khoảng 3,5 lần mà mức an toàn còn cao hơn."),
        ((7, 8, 9), "Bảng bên phải so sánh chi tiết: khóa RSA 2048 bit so với 256 bit của ECDSA, mức an toàn khoảng 112 bit so với 128 bit,"),
        ((10, 11), "chữ ký 256 byte so với khoảng 72 byte; RSA-PSS dùng salt ngẫu nhiên, còn ECDSA cần một số k bí mật mới cho mỗi lần ký. "
                   "Ghi nhớ chi tiết số k này, vì nó sẽ quay lại ở tấn công thứ tư."),
        ((12,), "Một điểm bảo mật quan trọng: thuật toán do khóa đã đăng ký quyết định, client không tự chọn được, nên kẻ tấn công không thể ép hạ cấp thuật toán."),
    ], ["Đợi hai thanh RSA và ECDSA chạy xong hiệu ứng rồi mới so sánh."],
     "Lý thuyết là vậy; còn hệ thống chạy thực tế thế nào thì mời bạn Khánh demo trực tiếp."),

    (K, 5, "3:00 – 3:40", [
        ((1, 2), "Cảm ơn Vân Anh. Từ một cặp khóa đến một tài liệu đã được xác thực, chữ ký trong SecureSign đi qua năm bước."),
        ((3,), "Một: tạo khóa ngay trong trình duyệt, khóa riêng được mã hóa."),
        ((4,), "Hai: chứng minh sở hữu, tức là ký một thử thách dùng một lần do máy chủ gửi."),
        ((5,), "Ba: ký file PDF; giá trị băm SHA-256 được ký bằng RSA-PSS hoặc ECDSA, tạo ra file chữ ký .sig."),
        ((6,), "Bốn: máy chủ kiểm tra lại chữ ký rồi cấp một biên nhận có chữ ký của máy chủ."),
        ((7,), "Năm: gửi và xác thực; chỉ người gửi và người nhận mới xem được tài liệu."),
        ((8,), "Bây giờ em demo trực tiếp."),
    ], ["Khi nút LIVE DEMO hiện ra: chuyển sang slide 6 rồi bấm Cmd+Tab (Alt+Tab) sang trình duyệt."], None),

    (K, 6, "3:40 – 5:20", [
        ((1, 2), "Demo gồm ba nhân vật: Alice ký, Bob xác thực, còn Eve sửa tài liệu."),
        ((3,), "(Cửa sổ Alice) Em kéo file contract-demo.pdf vào ô ký, chọn file khóa alice.key.json, nhập mật khẩu khóa. "
               "Khóa được giải mã ngay trong trình duyệt và ký bằng RSA-PSS. Máy chủ kiểm tra lại và cấp biên nhận số này; em tải file .sig về."),
        ((4,), "(Trang Gửi tài liệu) Em gửi PDF và chữ ký cho bob@securesign-demo.com. Máy chủ kiểm tra chữ ký thêm một lần trước khi chuyển đi."),
        ((5,), "(Cửa sổ Bob) Bên Bob, tài liệu đã nằm trong hộp thư. Bấm Kiểm tra: HỢP LỆ, và khóa của Alice đã được Bob đánh dấu tin cậy sau khi đối chiếu fingerprint."),
        ((6,), "Giờ em đóng vai Eve: file contract-demo-tampered.pdf đã bị sửa 1.000 USD thành 9.000 USD, kèm đúng file .sig cũ của Alice. "
               "Kết quả: KHÔNG HỢP LỆ, vì chỉ sửa một ký tự là giá trị băm thay đổi hoàn toàn."),
        ((7,), "(Chỉ nói nếu demo gặp sự cố) Em xin dùng ảnh chụp trên slide; đầy đủ các bước có trong báo cáo, Hình 4.2 đến 4.11."),
    ], ["Chrome cửa sổ thường = Alice (đã đăng nhập); cửa sổ ẩn danh = Bob (đã đăng nhập, đã tin cậy khóa Alice).",
        "Alice: Ký tài liệu → kéo demo_data/contract-demo.pdf → chọn demo_data/alice.key.json → mật khẩu DemoKey@2026 → Tạo chữ ký số → Tải chữ ký .sig.",
        "Alice: Gửi tài liệu → bob@securesign-demo.com → chọn khóa Alice → PDF + .sig vừa tải → Kiểm tra và gửi.",
        "Bob: Hộp thư tài liệu → Làm mới → Kiểm tra.",
        "Bob: Xác thực chữ ký → demo_data/contract-demo-tampered.pdf + file .sig → khóa của Alice → Xác thực.",
        "Xong thì quay lại slide 6. Nếu demo lỗi: đứng ở slide 6, nói câu dự phòng và kể theo ảnh chụp."], None),

    (K, 7, "5:20 – 6:30", [
        ((1, 2), "Hai tấn công đầu tiên là sửa nội dung và đánh tráo khóa."),
        ((3, 4, 5, 6), "Tấn công 1 là điều vừa thấy trong demo: Eve chặn hợp đồng đã ký, sửa 1.000 thành 9.000 USD rồi gửi tiếp kèm chữ ký gốc của Alice."),
        ((7,), "Bị từ chối, vì giá trị băm của PDF đã sửa không còn khớp với cái Alice đã ký, và Eve không thể ký lại khi không có khóa riêng của Alice."),
        ((8, 9, 10), "Tấn công 2 tinh vi hơn: Eve không cần lấy trộm khóa riêng. Khóa công khai của Alice vốn ai cũng tải được, "
                     "nên Eve tải về và đăng ký nó dưới tài khoản của mình. Nếu được chấp nhận, mọi PDF Alice ký sẽ hiện là do Eve ký."),
        ((11,), "Nhưng máy chủ bắt Eve ký một thử thách mới, và Eve chỉ ký được bằng khóa của chính mình."),
        ((12,), "Kết quả: bị từ chối với mã 400 vì chứng minh sở hữu thất bại, và thêm mã 409 vì fingerprint đó đã thuộc về Alice. "
                "Trường hợp này có test tự động gọi đúng API thật."),
    ], ["Chỉ vào ô xanh REJECTED của từng cột khi nó hiện ra."],
     "Hai tấn công này là về toàn vẹn và xác thực. Còn tính chống chối bỏ, phần quan trọng nhất của đề tài, mời bạn Tú trình bày."),

    (T, 8, "6:30 – 7:50", [
        ((1, 2), "Cảm ơn Khánh. Để chống chối bỏ, mỗi sự kiện trong SecureSign trở thành một biên nhận có chữ ký và được nối thành chuỗi."),
        ((3, 4, 5, 6), "Bốn biên nhận này ứng với đúng luồng vừa demo: đăng ký khóa, ký PDF, gửi tài liệu và người nhận xác thực. "
                       "Mỗi biên nhận chứa prev_hash là giá trị băm của biên nhận trước, có hash của chính nó, và có chữ ký ECDSA của máy chủ. "
                       "Vì vậy sửa, xóa hay chèn một mục là chuỗi đứt ngay tại đó."),
        ((7, 8, 9), "Ba thứ này cộng lại tạo nên chống chối bỏ: chữ ký PDF trả lời AI đã ký, biên nhận của máy chủ trả lời CÁI GÌ và KHI NÀO, "
                    "còn chuỗi băm chứng minh lịch sử chưa bị viết lại."),
        ((10,), "(Demo) Đây là biên nhận Bob vừa tải: hợp lệ, do máy chủ ký, và vẫn nằm trong chuỗi. Bên admin bấm kiểm tra toàn vẹn: cả chuỗi nguyên vẹn. "
                "Trọng tài không tin máy chủ cũng tự kiểm tra được ngoại tuyến bằng script verify_receipt.py."),
    ], ["Bob (cửa sổ ẩn danh): Hộp thư → nút Biên nhận → Xác thực chữ ký → Kiểm tra biên nhận → chọn file vừa tải → Kiểm tra.",
        "Admin (Safari, đã đăng nhập admin@securesign-demo.com): Quản trị → Kiểm tra toàn vẹn.",
        "Demo không quá 40 giây; xong quay lại slide 8."], None),

    (T, 9, "7:50 – 8:50", [
        ((1, 2), "Tiếp theo là hai tấn công còn lại: chối bỏ chữ ký, và dùng lại số nonce."),
        ((3, 4), "Tấn công 3: Alice nói mình ký sau đó một tuần và đưa ra một biên nhận ghi ngày muộn hơn. Biên nhận đó bị từ chối vì không được ký bằng khóa của SecureSign."),
        ((5,), "Nếu người nội bộ sửa trực tiếp mục số 2 trong database, giá trị băm không còn khớp và chuỗi báo đứt tại mục 2."),
        ((6,), "Kể cả khi họ tính lại toàn bộ hash cho khớp, chữ ký của máy chủ trên mục đó vẫn sai, nên vẫn bị phát hiện."),
        ((7, 8), "Tấn công 4 chính là số k mà Vân Anh đã nhắc: nếu hai chữ ký ECDSA dùng chung k, chúng sẽ có cùng giá trị r."),
        ((9, 10), "Khi đó chỉ với hai công thức này, kẻ tấn công tính ra k rồi ra luôn khóa riêng, chỉ từ hai chữ ký công khai. Đây chính là lỗi của PS3 năm 2010."),
        ((11,), "SecureSign không tự cài ECDSA mà dùng Web Crypto của trình duyệt, nơi mỗi chữ ký có một k bí mật mới, nên r luôn khác và không giải ra được khóa."),
    ], ["Cột trái là tấn công 3, cột phải là tấn công 4; nói theo thứ tự hiện của từng dòng."], None),

    (T, 10, "8:50 – 9:30", [
        ((1, 2), "Khi rà lại code, nhóm còn tìm và sửa ba lỗi bảo mật thật."),
        ((3,), "Thứ nhất: giả mạo header X-Forwarded-For, mỗi request một IP giả, để vượt giới hạn đăng nhập, tức là đoán mật khẩu không giới hạn. "
               "Giờ header này chỉ được tin khi chạy sau Caddy hoặc Vercel; thử 10 lần là bị chặn với mã 429."),
        ((4,), "Thứ hai: email chưa có tài khoản được phản hồi nhanh hơn, làm lộ email nào đã đăng ký. Giờ lần nào cũng chạy một phép kiểm tra Argon2."),
        ((5,), "Thứ ba: thiếu một import trong đoạn khóa PostgreSQL khiến máy chủ sập khi triển khai thật; đã sửa, và cả ba lỗi đều có test."),
        ((6, 7, 8, 9, 10), "Hướng phát triển khi đưa vào thực tế: chứng thư số từ CA, dấu thời gian RFC 3161 của bên thứ ba, lưu khóa trong HSM, và nhúng chữ ký theo chuẩn PAdES."),
    ], [], None),

    (T, 11, "9:30 – 10:00", [
        ((1, 2), "Kết luận: chi tiết cài đặt mới là thứ quyết định độ an toàn."),
        ((3,), "Toàn vẹn và xác thực đến từ việc luôn kiểm tra lại chữ ký và bắt buộc chứng minh sở hữu khóa."),
        ((4,), "Chống chối bỏ đến từ biên nhận có chữ ký trong chuỗi băm không thể sửa lén."),
        ((5,), "Và khóa riêng không bao giờ rời khỏi trình duyệt của người dùng."),
        ((6, 7), "Mã nguồn và báo cáo nằm ở repository trên màn hình. Nhóm em xin cảm ơn thầy và các bạn đã lắng nghe, và rất mong nhận được câu hỏi."),
    ], ["Dừng ở slide này trong suốt phần hỏi đáp."], None),
]
