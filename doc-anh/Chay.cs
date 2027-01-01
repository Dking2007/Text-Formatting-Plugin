// Chạy lõi đọc ảnh từ dòng lệnh, chỉ để thử, không nằm trong gói phát hành.
//   Chay.exe kq.docx anh1.jpg ...    0 là xong, 1 là lỗi, lời báo ở kq.docx.loi.txt
//   Chay.exe --nan ra.png anh.jpg    chỉ nắn phẳng rồi lưu ảnh để xem bằng mắt
//   Chay.exe --dau vao.txt ra.txt    đưa từng câu qua phần sửa dấu
using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;

static class Chay
{
    static int Main(string[] a)
    {
        try
        {
            if (a[0] == "--nan") { using (var n = new Nguon(a[2])) using (var b = n.Lay(0)) using (var r = Nan.RaBitmap(Nan.Lam(b).In)) r.Save(a[1]); return 0; }
            if (a[0] == "--dau") { File.WriteAllLines(a[2], File.ReadAllLines(a[1], Encoding.UTF8).Select(BoDoc.ThuSua), Encoding.UTF8); return 0; }
            var t = DocAnh.Doc(a.Skip(1).ToArray(), null);
            DocAnh.GhiDocx(a[0], t);
            File.WriteAllLines(a[0] + ".do.txt", new[] { DocAnh.LaVanBan(t) ? "văn bản" : "trang rời" }.Concat(t.SelectMany(x => x.Ds).Select(d => d.Cho + "\t" + d + "\t" + d.Nghi)), Encoding.UTF8);
            return 0;
        }
        catch (Exception e) { File.WriteAllText(a[0] + ".loi.txt", DocAnh.LoiBao(e) + (e is Loi ? "" : "\n" + e), Encoding.UTF8); return 1; }
    }
}
