"""Build the presentation script (Vietnamese) as a Word document.

Usage: python3 make_script.py   ->  ../../presentation/Kich_ban_thuyet_trinh_N05_G05.docx
"""
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = Path(__file__).resolve().parents[2] / "presentation" / "Kich_ban_thuyet_trinh_N05_G05.docx"
INK, TEAL, ROSE, MUTED = RGBColor(0x0B, 0x1B, 0x33), RGBColor(0x0F, 0x8A, 0x7E), RGBColor(0xC5, 0x3B, 0x45), RGBColor(0x5B, 0x6B, 0x80)
SPEAKER_COLOR = {"A": "2DD4BF", "K": "60A5FA", "T": "FBBF24"}

from onscreen import beats
from script_content import SLIDES

A = "Triệu Ngọc Vân Anh (524H0005)"
K = "Dương Trần Quốc Khánh (523H0040)"
T = "Nguyễn Võ Thanh Tú (523H0189)"

# --------------------------------------------------------------------------- content
QA = [
    ("Tại sao ký trong trình duyệt mà không ký trên máy chủ?", "Khánh",
     "Để khóa riêng không bao giờ rời khỏi máy người dùng. Máy chủ bị hack cũng không lộ khóa, và máy chủ không thể ký thay người dùng, nên chữ ký mới có giá trị chống chối bỏ."),
    ("Làm sao biết khóa công khai đúng là của Alice ngoài đời?", "Khánh",
     "Proof-of-possession chứng minh khóa thuộc về tài khoản, còn tài khoản là ai ngoài đời thì người nhận phải đối chiếu fingerprint qua kênh khác rồi mới đánh dấu tin cậy. Muốn tự động hóa cần PKI với chứng thư từ CA: đây là hướng phát triển."),
    ("RSA-PSS khác RSA PKCS#1 v1.5 thế nào, sao chọn PSS?", "Vân Anh",
     "PSS thêm salt ngẫu nhiên và padding dựa trên hàm băm, có chứng minh an toàn; nó phá cấu trúc nhân của RSA \"sách giáo khoa\". v1.5 vẫn dùng được nhưng không có chứng minh an toàn chặt."),
    ("Sao tấn công dùng lại nonce không demo chạy thật?", "Vân Anh",
     "Các thư viện đã kiểm định (Web Crypto, cryptography) cố tình không cho chọn k, nên muốn chạy phải tự viết ECDSA có lỗi. Nhóm tập trung vào hệ thống thật, nên trình bày tấn công bằng sơ đồ luồng và công thức, kèm lý do SecureSign không bị ảnh hưởng."),
    ("Nếu khóa ký biên nhận của máy chủ bị lộ thì sao?", "Tú",
     "Người có khóa đó có thể tạo biên nhận giả và viết lại cả chuỗi. Vì vậy khóa nên nằm trong HSM hoặc kho bí mật (biến SECURESIGN_RECEIPT_KEY_PEM), và nên định kỳ công bố hoặc đóng dấu thời gian RFC 3161 cho hash cuối chuỗi."),
    ("Admin xóa vài mục cuối chuỗi thì có phát hiện được không?", "Tú",
     "Kiểm tra nội bộ không phát hiện được việc cắt đuôi, nhưng người dùng vẫn giữ biên nhận đã tải về, và biên nhận đó sẽ báo là không còn trong chuỗi. Cách triệt để là neo hash cuối chuỗi ra bên ngoài, đây là giới hạn nhóm đã ghi trong báo cáo."),
    ("Chữ ký này có giá trị pháp lý không?", "Tú",
     "Chưa. Đây là đồ án học tập: chữ ký tách rời, không có chứng thư CA, không có dấu thời gian của bên thứ ba và không theo chuẩn PAdES."),
    ("Sửa PDF nhưng giữ nguyên nội dung hiển thị thì sao?", "Khánh",
     "Chữ ký phủ toàn bộ byte của file, nên đổi bất kỳ byte nào cũng làm chữ ký sai, kể cả khi nội dung nhìn giống nhau."),
]

PREP = [
    "Chạy máy chủ: cd source && .venv/bin/python -m uvicorn backend.app.main:app --port 8000, rồi mở http://127.0.0.1:8000.",
    "Chrome cửa sổ thường: đăng nhập alice@securesign-demo.com / Alice@Demo2026, mở sẵn trang Ký tài liệu.",
    "Chrome cửa sổ ẩn danh: đăng nhập bob@securesign-demo.com / Bob@Demo2026; vào Quản lý khóa, đánh dấu tin cậy khóa của Alice trước buổi.",
    "Safari: đăng nhập admin@securesign-demo.com / Admin@Demo2026, mở trang Quản trị.",
    "Mở Finder ở thư mục source/demo_data (contract-demo.pdf, contract-demo-tampered.pdf, alice.key.json). Mật khẩu khóa: DemoKey@2026.",
    "Phóng to trình duyệt (Cmd/Ctrl +) cho người ngồi cuối phòng đọc được; tắt thông báo hệ thống.",
    "Chạy thử toàn bộ một lần, bấm giờ: mỗi người không quá thời lượng đã chia.",
    "Mở slide ở chế độ trình chiếu. Hiệu ứng tự chạy khi chuyển slide, không cần bấm thêm.",
]

BACKUP = [
    "Máy chủ không chạy: đứng ở slide 6 và slide 8, kể theo ảnh chụp; báo cáo có đủ ảnh từ Hình 4.2 đến Hình 4.14.",
    "Không mạng: không ảnh hưởng, hệ thống chạy hoàn toàn trên máy (127.0.0.1).",
    "Quên mật khẩu tài khoản mẫu: xem bảng tài khoản mẫu trong README. Muốn làm lại từ đầu thì xóa source/storage/securesign.db rồi chạy lại máy chủ.",
    "Lố giờ: Khánh bỏ bước Bob đánh dấu tin cậy (đã làm sẵn); Tú bỏ phần admin, chỉ kiểm tra biên nhận.",
]


# --------------------------------------------------------------------------- helpers
def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hex_color)
    tcPr.append(sh)


def para(doc, text="", size=11, bold=False, italic=False, color=None, space_after=4, align=None, style=None):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text); r.font.size = Pt(size); r.bold = bold; r.italic = italic
        if color: r.font.color.rgb = color
    p.paragraph_format.space_after = Pt(space_after)
    if align: p.alignment = align
    return p


def heading(doc, text, level):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        r.font.color.rgb = INK
    return h


def main():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Cm(2.0))
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    st = doc.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    for name in ("Heading 1", "Heading 2", "Heading 3"):
        doc.styles[name].font.name = "Arial"

    para(doc, "KỊCH BẢN THUYẾT TRÌNH CUỐI KỲ", 20, True, color=INK, space_after=2)
    para(doc, "SecureSign Cloud · Digital Signatures in Practice · Nhóm N05_G05", 12, color=TEAL, space_after=2)
    para(doc, "Môn Nhập môn Bảo mật thông tin · GV: TS. Huỳnh Ngọc Tú · Thời lượng: 10 phút (gồm demo trực tiếp)", 10, color=MUTED, space_after=10)
    para(doc, "Slide trình chiếu bằng tiếng Anh (Presentation_SecureSign_N05_G05.pptx), lời thoại bằng tiếng Việt. "
              "Mỗi phần gồm: lời thoại (nói gần đúng như viết, không cần thuộc lòng từng chữ), thao tác cần làm, và câu chuyển giao để phần sau nối liền phần trước.",
         10.5, italic=True, color=MUTED, space_after=10)

    heading(doc, "1. Phân công và thời gian", 1)
    rows = [("Người trình bày", "Slide", "Thời gian", "Nội dung")]
    rows += [(A, "1 – 4", "0:00 – 3:00", "Mở đầu, vấn đề, kiến trúc, so sánh RSA và ECDSA"),
             (K, "5 – 7", "3:00 – 6:30", "Luồng ký số, demo trực tiếp, tấn công 1–2"),
             (T, "8 – 11", "6:30 – 10:00", "Chống chối bỏ (demo ngắn), tấn công 3–4, lỗi đã sửa, kết luận")]
    tbl = doc.add_table(rows=len(rows), cols=4); tbl.style = "Table Grid"; tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = [Cm(5.2), Cm(1.6), Cm(2.6), Cm(7.6)]
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = tbl.cell(i, j); c.width = widths[j]; c.text = ""
            r = c.paragraphs[0].add_run(v); r.font.size = Pt(10); r.bold = i == 0
            if i == 0: shade(c, "0B1B33"); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif j == 0: shade(c, ["", "D5F7F1", "DCEBFE", "FEF3C7"][i])
    para(doc, "", space_after=6)

    heading(doc, "2. Chuẩn bị trước buổi thuyết trình", 1)
    for t in PREP:
        para(doc, t, 10.5, style="List Bullet", space_after=2)

    heading(doc, "3. Kịch bản chi tiết (bám theo từng slide)", 1)
    para(doc, "Cột trái liệt kê đúng những gì hiện trên slide, theo thứ tự animation (lấy tự động từ file slide). "
              "Cột phải là lời thoại cho đúng các mục đó: nói tới đâu, mục đó vừa hiện tới đó.", 10, italic=True, color=MUTED, space_after=6)
    screen = beats()
    names = {"A": A, "K": K, "T": T}
    current, part_no = None, 0
    CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮"
    for spk, no, time, segments, actions, handoff in SLIDES:
        items = screen[no - 1]
        covered = [b for seg, _ in segments for b in seg]
        assert covered == list(range(1, len(items) + 1)), f"slide {no}: script covers {covered}, slide has {len(items)} items"
        if spk != current:
            current = spk; part_no += 1
            heading(doc, f"Phần {part_no} · {names[spk]}", 2)
        tbl = doc.add_table(rows=len(segments) + 1, cols=2); tbl.style = "Table Grid"
        top = tbl.cell(0, 0).merge(tbl.cell(0, 1)); shade(top, "0B1B33"); top.text = ""
        r = top.paragraphs[0].add_run(f"Slide {no} · {items[1] if len(items) > 1 else items[0]}")
        r.bold = True; r.font.size = Pt(11.5); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r = top.paragraphs[0].add_run(f"     ⏱ {time}"); r.font.size = Pt(10); r.font.color.rgb = RGBColor(0x2D, 0xD4, 0xBF)
        for k, (seg, speech) in enumerate(segments, start=1):
            left, right = tbl.cell(k, 0), tbl.cell(k, 1)
            left.width, right.width = Cm(6.3), Cm(10.7)
            shade(left, "F4F7FB"); left.text = ""; right.text = ""
            for n, b in enumerate(seg):
                q = left.paragraphs[0] if n == 0 else left.add_paragraph()
                rr = q.add_run(CIRCLED[b - 1] + " "); rr.bold = True; rr.font.size = Pt(9.5); rr.font.color.rgb = TEAL
                rr = q.add_run(items[b - 1]); rr.font.size = Pt(9); rr.font.color.rgb = MUTED
                q.paragraph_format.space_after = Pt(1)
            rr = right.paragraphs[0].add_run("“" + speech + "”"); rr.font.size = Pt(10.5)
        if actions or handoff:
            box = doc.add_table(rows=1, cols=1); box.style = "Table Grid"; cell = box.cell(0, 0); cell.text = ""
            first = True
            if actions:
                q = cell.paragraphs[0]; first = False
                rr = q.add_run("Thao tác"); rr.bold = True; rr.font.size = Pt(10); rr.font.color.rgb = ROSE
                for a in actions:
                    q = cell.add_paragraph(); rr = q.add_run("▸ " + a); rr.font.size = Pt(10); rr.font.color.rgb = MUTED
                    q.paragraph_format.space_after = Pt(1)
            if handoff:
                q = cell.paragraphs[0] if first else cell.add_paragraph()
                rr = q.add_run("Chuyển giao → "); rr.bold = True; rr.font.size = Pt(10); rr.font.color.rgb = INK
                rr = q.add_run("“" + handoff + "”"); rr.italic = True; rr.font.size = Pt(10.5)
        para(doc, "", space_after=4)

    heading(doc, "4. Phương án dự phòng", 1)
    for t in BACKUP:
        para(doc, t, 10.5, style="List Bullet", space_after=2)

    heading(doc, "5. Câu hỏi dự kiến và người trả lời", 1)
    tbl = doc.add_table(rows=len(QA) + 1, cols=3); tbl.style = "Table Grid"
    widths = [Cm(5.0), Cm(1.8), Cm(10.2)]
    for j, v in enumerate(("Câu hỏi", "Trả lời", "Ý chính")):
        c = tbl.cell(0, j); c.width = widths[j]; c.text = ""; shade(c, "0B1B33")
        r = c.paragraphs[0].add_run(v); r.bold = True; r.font.size = Pt(10); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, (qq, who, ans) in enumerate(QA, start=1):
        for j, v in enumerate((qq, who, ans)):
            c = tbl.cell(i, j); c.width = widths[j]; c.text = ""
            r = c.paragraphs[0].add_run(v); r.font.size = Pt(10); r.bold = j == 0
    para(doc, "", space_after=4)
    para(doc, "Nguyên tắc chung: người được hỏi trả lời trong khoảng 30 giây; nếu chưa chắc, người phụ trách phần liên quan bổ sung. "
              "Trả lời thẳng vào giới hạn của hệ thống (đã ghi trong báo cáo, mục 6.3) thay vì né tránh.", 10, italic=True, color=MUTED)

    OUT.parent.mkdir(exist_ok=True)
    doc.save(OUT)
    import json                                   # speaker notes for the deck (deck.js reads this)
    notes = {no: f"{names[spk]} · {time}\n\n" + "\n\n".join(sp for _, sp in segments)
             + ("\n\nThao tác: " + " | ".join(actions) if actions else "")
             + (f"\n\nChuyển giao: {handoff}" if handoff else "")
             for spk, no, time, segments, actions, handoff in SLIDES}
    (Path(__file__).parent / "notes.json").write_text(json.dumps(notes, ensure_ascii=False, indent=1))
    print("saved", OUT)


if __name__ == "__main__":
    main()
