let keHoachHTML = "";

function taoKeHoach() {
  const lop = document.getElementById("lop").value;
  const mon = document.getElementById("mon").value;
  const chude = document.getElementById("chude").value;
  const sotiet = document.getElementById("sotiet").value;

  if (!chude) {
    alert("Vui lòng nhập chủ đề hoặc bài học!");
    return;
  }

  keHoachHTML = `
  <h2>KẾ HOẠCH BÀI DẠY</h2>
  <p><strong>Lớp:</strong> ${lop}</p>
  <p><strong>Môn:</strong> ${mon}</p>
  <p><strong>Chủ đề:</strong> ${chude}</p>
  <p><strong>Số tiết:</strong> ${sotiet}</p>

  <h3>I. Mục tiêu</h3>
  <ul>
    <li>Kiến thức: Học sinh hiểu và vận dụng được nội dung của chủ đề.</li>
    <li>Kỹ năng: Phát triển năng lực giải quyết vấn đề, hợp tác và tự học.</li>
    <li>Phẩm chất: Trung thực, chăm chỉ, có tinh thần học tập tích cực.</li>
  </ul>

  <h3>II. Chuẩn bị</h3>
  <ul>
    <li>Giáo viên: Giáo án, tài liệu, phương tiện dạy học.</li>
    <li>Học sinh: Ôn tập kiến thức liên quan, chuẩn bị dụng cụ học tập.</li>
  </ul>

  <h3>III. Tiến trình dạy học (${sotiet} tiết)</h3>
  <ol>
    <li>Hoạt động khởi động (5’)</li>
    <li>Hoạt động hình thành kiến thức (25’)</li>
    <li>Hoạt động luyện tập (10’)</li>
    <li>Hoạt động vận dụng (5’)</li>
    <li>Hoạt động tìm tòi mở rộng (nếu có)</li>
  </ol>

  <h3>IV. Đánh giá</h3>
  <p>Đánh giá qua quan sát, bài tập, và sản phẩm học tập.</p>
  `;

  document.getElementById("ketqua").innerHTML = keHoachHTML;
  document.getElementById("downloadBtn").style.display = "block";
}

function taiFileWord() {
  const { Document, Packer, Paragraph, TextRun } = window.docx;

  // Chuyển HTML sang văn bản thô
  const plainText = keHoachHTML
    .replace(/<[^>]+>/g, "")
    .replace(/\s+/g, " ")
    .trim();

  const doc = new Document({
    sections: [{
      properties: {},
      children: [
        new Paragraph({
          children: [new TextRun({ text: "KẾ HOẠCH BÀI DẠY", bold: true, size: 32 })],
          alignment: "center",
        }),
        new Paragraph(""),
        new Paragraph(plainText)
      ]
    }]
  });

  Packer.toBlob(doc).then(blob => {
    saveAs(blob, "KeHoachBaiDay.docx");
  });
}
