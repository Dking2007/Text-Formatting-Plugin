// Lõi đọc ảnh: mở ảnh, TIFF nhiều trang, PDF; đọc; ghép dòng thành đoạn; ghi file Word. Không dùng mạng, không cần chương trình ngoài.
// Viết theo C# 5 vì biên dịch bằng csc.exe có sẵn trong Windows.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Windows.Data.Pdf;
using Windows.Foundation;
using Windows.Storage.Streams;

class Loi : Exception { public Loi(string s) : base(s) { } }

static class DocAnh
{
    const int TOI_DA = 50;           // số trang một lần

    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    static extern int StrCmpLogicalW(string a, string b);

    public static string LoiBao(Exception e)
    {
        var g = e is AggregateException ? ((AggregateException)e).Flatten().InnerExceptions[0] : e;
        return g is Loi ? g.Message : "Không làm xong được: " + g.Message;
    }

    // tienDo: trang đang đọc, tổng số trang. Trả về false để dừng.
    public static List<Trang> Doc(string[] tep, Func<int, int, bool> tienDo)
    {
        if (tep.Length == 0) throw new Loi("Chưa chọn ảnh nào.");
        tep = (string[])tep.Clone();
        Array.Sort(tep, StrCmpLogicalW);                                     // trang 2 đứng trước trang 10
        var nguon = new List<Nguon>();
        try
        {
            foreach (string t in tep) nguon.Add(new Nguon(t));
            int tong = nguon.Sum(n => n.SoTrang), dang = 0;
            if (tong > TOI_DA) throw new Loi("Mỗi lần chỉ đọc tối đa " + TOI_DA + " trang, ở đây có " + tong + " trang.");
            var kq = new List<Trang>();
            foreach (var n in nguon)
                for (int i = 0; i < n.SoTrang; i++)
                {
                    if (tienDo != null && !tienDo(++dang, tong)) throw new OperationCanceledException();
                    using (var b = n.Lay(i))
                    {
                        var t = DocTrang(b);
                        // Một trang trắng trong tập nhiều trang là chuyện thường
                        if (t.Ds.Any()) kq.Add(t);
                        else if (tong == 1) throw new Loi("Không thấy chữ in trong " + n.Ten + ". Kiểm tra ảnh có quá mờ không.");
                    }
                }
            if (kq.Count == 0) throw new Loi("Không thấy chữ in trong các trang đã chọn.");
            return kq;
        }
        finally { foreach (var n in nguon) n.Dispose(); }
    }

    static Trang DocTrang(Bitmap b)
    {
        Trang tot = DocMotHuong(b); double diem = BoDoc.DoTin(tot.Ds);
        // Đọc quá kém thì có thể trang nằm ngang hoặc lộn ngược: thử ba hướng còn lại
        if (diem < 45)
        {
            for (int q = 0; q < 3; q++)
            {
                b.RotateFlip(RotateFlipType.Rotate90FlipNone);
                var t = DocMotHuong(b);
                if (BoDoc.DoTin(t.Ds) > diem + 10 && BoDoc.SoChac(t.Ds) > 2 * BoDoc.SoChac(tot.Ds)) { tot = t; diem = BoDoc.DoTin(t.Ds); }
            }
        }
        return tot;
    }

    static Trang DocMotHuong(Bitmap b)
    {
        var t = BoCuc.Tach(Nan.Lam(b));
        BoDoc.Doc(t.Ds.ToList());
        foreach (var p in t.Phan) if (p.Bang != null) DienSoThuTu(p.Bang);
        NhanDauSao(t);
        // Chỗ chữ ký và gạch trang trí trong khối tiêu đề, khối ký không phải chỗ để điền. Một chữ cái đứng riêng là mẩu chữ ký.
        foreach (var d in t.Phan.Where(p => p.Cot != null).SelectMany(p => p.Cot).SelectMany(c => c)) if (d.Ds.All(c => c.S == "……") || d.ToString().Length == 1 && char.IsLetter(d.ToString()[0])) d.Ds.Clear();
        var tieuDe = t.Phan.Take(2).FirstOrDefault(p => p.Cot != null);
        if (tieuDe != null) foreach (var d in tieuDe.Cot[0]) BoDoc.SuaDongSo(d);
        // Nét chữ ký rơi xuống dưới khối ký
        if (t.Phan.Count > 2 && t.Phan[t.Phan.Count - 2].Cot != null && t.Phan[t.Phan.Count - 1].Than != null) foreach (var d in t.Phan[t.Phan.Count - 1].Than) if (d.ToString().Contains("……") && d.ToString().Count(char.IsLetterOrDigit) <= 4) d.Ds.Clear();
        // Dòng chữ tí hon trên cùng là thông tin của chữ ký số đóng đè lên trang, không phải lời văn bản
        if (t.Phan.Count > 1 && t.Phan[0].Than != null) foreach (var d in t.Phan[0].Than) if (d.Y2 < 0.08 * t.Rong && d.CaoChu < 0.72 * t.Chu) d.Ds.Clear();
        Func<Dong, bool> trong = d => d.ToString() == "";
        foreach (var p in t.Phan)
        {
            if (p.Than != null) p.Than.RemoveAll(d => trong(d));
            else if (p.Cot != null) foreach (var c in p.Cot) c.RemoveAll(d => trong(d));
            else foreach (var o in p.Bang.O) o.Ds.RemoveAll(d => trong(d));
        }
        t.Phan.RemoveAll(p => p.Than != null && p.Than.Count == 0 || p.Cot != null && p.Cot.All(c => c.Count == 0));
        return t;
    }

    // Cột đầu là số thứ tự mà đọc sai vài số: quá nửa số đã đúng thứ tự thì điền nốt
    static void DienSoThuTu(Bang b)
    {
        var o = b.O.Where(x => x.Cot == 0 && x.SoCot == 1 && x.Hang > 0).OrderBy(x => x.Hang).ToList();
        if (o.Count < 3) return;
        var so = o.Select(x => { int n; return int.TryParse(string.Join("", x.Ds.Select(d => d.ToString())).Trim('.', ' '), out n) ? n : -1; }).ToList();
        int lech = Enumerable.Range(0, o.Count).Where(i => so[i] >= 0).GroupBy(i => so[i] - i).OrderByDescending(g => g.Count()).Select(g => g.Key).FirstOrDefault();
        if (Enumerable.Range(0, o.Count).Count(i => so[i] == lech + i) * 2 <= o.Count) return;
        for (int i = 0; i < o.Count; i++)
        {
            if (so[i] == lech + i || o[i].Ds.Count == 0 || o[i].Ds.Sum(d => d.ToString().Length) > 3) continue;
            var d0 = o[i].Ds[0]; d0.Ds = new List<Chu> { new Chu { S = (lech + i).ToString(), Diem = 50, X1 = d0.X1, X2 = d0.X2 } }; d0.Nghi = "điền theo thứ tự"; o[i].Ds = new List<Dong> { d0 };
        }
    }

    // Dấu sao giữa hai phần của văn bản Đảng chỉ là một mẩu nhỏ nên bộ đọc trả về đủ thứ: nhận theo hình và chỗ đứng
    static void NhanDauSao(Trang t)
    {
        foreach (var ds in t.Phan.SelectMany(p => p.Than != null ? new[] { p.Than } : p.Cot != null ? p.Cot.ToArray() : new List<Dong>[0]))
            for (int i = 1; i < ds.Count; i++)
            {
                Dong d = ds[i], tren = ds[i - 1]; int cao = d.Cao, rong = d.X2 - d.X1;
                if (d.Ds.Count > 1 || d.SoKhoi != 1 || d.ToString().Any(char.IsLetterOrDigit) && d.Ds[0].Diem > 80) continue;
                if (cao < 0.35 * t.Chu || cao > 1.1 * t.Chu || rong < 0.35 * t.Chu || rong > 1.1 * t.Chu || Math.Abs(d.Giua - tren.Giua) > 0.6 * t.Chu || d.Y1 - tren.Y2 > 2 * t.Chu || !LaHoa(tren.ToString())) continue;
                d.Ds = new List<Chu> { new Chu { S = "*", Diem = 90, X1 = d.X1, X2 = d.X2 } }; d.Trong.Clear(); d.Nghi = "";
            }
    }

    static bool LaHoa(string s) { return s.Any(char.IsLetter) && s == s.ToUpper(); }

    // Trang đầu có Quốc hiệu hoặc tiêu đề của Đảng thì mới là một văn bản để đưa vào khung. Trang giữa, phụ lục, trang sách thì giữ như bản giấy.
    public static bool LaVanBan(List<Trang> trang)
    {
        return trang.Count > 0 && trang[0].Ds.Take(14).Select(d => BoDoc.BoDau(d.ToString())).Any(s => s.Length < 60 && (s.Contains("cong hoa xa hoi") || s.Contains("chu nghia viet nam") || s.Contains("doc lap - tu do") || s.Contains("dang cong san viet nam")));
    }

    // ---------- Ghép dòng thành đoạn ----------
    static void GhepDoan(List<Dong> ds, int le, int lePhai, int w, StringBuilder b)
    {
        Dong truoc = null; var s = new List<Dong>(); bool truocGiua = false; double khoLe = Math.Max(1, lePhai - le);
        // Trang ít dòng dài thì lề phải đo không đúng. Từ ba dòng dài ngắn khác nhau mà cùng điểm giữa thì đó là trục giữa của trang.
        Func<IEnumerable<Dong>, int> timTruc = ung => ung.Select(d => d.Giua).FirstOrDefault(g => { var c = ung.Where(d => Math.Abs(d.Giua - g) < w * 0.015).ToList(); return c.Count >= 3 && c.Max(d => d.X1) - c.Min(d => d.X1) > w * 0.04; });
        int truc = timTruc(ds.Where(d => d.X1 - le > w * 0.09).ToList());
        Action xong = () =>
        {
            if (s.Count == 0) return;
            double thut = (s[0].X1 - le) / khoLe;
            // Cả đoạn thụt sâu: danh sách sau "Kính gửi", ngày tháng bên phải
            string canh = truocGiua ? GIUA : s.Min(d => d.X1) - le > 0.14 * khoLe ? "<w:ind w:left=\"" + (int)(thut * RONG) + "\"/>" : (thut > 0.025 ? "<w:ind w:firstLine=\"567\"/>" : "") + "<w:jc w:val=\"both\"/>";
            b.Append(Doan(s, canh, truocGiua ? 0 : 120)); s = new List<Dong>();
        };
        var co = ds.Where(x => x.ToString() != "").ToList();
        for (int i = 0; i < co.Count; i++)
        {
            var d = co[i];
            // Sau một đoạn dài trên trang cong, trục đã lệch xa: lấy lại theo cụm dòng giữa liền nhau
            if (d.X1 - le > w * 0.09 && (i == 0 || co[i - 1].X1 - le <= w * 0.09)) { int moiTruc = timTruc(co.Skip(i).TakeWhile(x => x.X1 - le > w * 0.09).ToList()); if (moiTruc > 0) truc = moiTruc; }
            bool giua = (Math.Abs(d.Giua - (le + lePhai) / 2) < w * 0.03 || truc > 0 && Math.Abs(d.Giua - truc) < w * 0.02) && d.X1 - le > w * 0.09 && !d.ToString().StartsWith("- ");
            if (giua && truc > 0) truc = d.Giua;                           // trang cong thì trục giữa lệch dần
            bool moi = truoc == null || giua || truocGiua
                || d.X1 - le > w * 0.025                                     // thụt đầu dòng
                || lePhai - PhaiCung(truoc) > w * 0.12                      // dòng trên dừng sớm
                || d.Y2 - truoc.Y2 > 2.6 * Math.Max(d.Cao, truoc.Cao);
            if (moi) { xong(); truocGiua = giua; }
            s.Add(d); truoc = d;
        }
        xong();
    }

    // Lề là chỗ ngoài cùng có ít nhất ba dòng cùng thẳng, để một dòng lệch hay vết bẩn không kéo lề đi
    static int Mep(List<int> x, int w)
    {
        for (int i = 0; i + 2 < x.Count; i++) if (x[i + 2] - x[i] < 0.015 * w) return x[i];
        return x.Count == 0 ? 0 : x[0];
    }

    static int PhaiCung(Dong d) { return d.Trong.Count == 0 ? d.X2 : Math.Max(d.X2, d.Trong.Max(v => v[1])); }

    // ---------- Ghi file Word ----------
    const string GIUA = "<w:jc w:val=\"center\"/>";

    static string Doan(List<Dong> ds, string canh, int cach)
    {
        var b = new StringBuilder("<w:p><w:pPr><w:spacing w:after=\"" + cach + "\"/>" + canh + "</w:pPr>");
        int co = ds.Count == 0 ? 14 : ds.GroupBy(d => d.Co).OrderByDescending(g => g.Sum(d => d.ToString().Length)).First().Key;
        string cum = ""; bool dam = false, ng = false, xem = false;
        Action xong = () =>
        {
            if (cum != "") b.Append("<w:r><w:rPr>" + (dam ? "<w:b/>" : "") + (ng ? "<w:i/>" : "") + (co != 14 ? "<w:sz w:val=\"" + 2 * co + "\"/><w:szCs w:val=\"" + 2 * co + "\"/>" : "") + (xem ? "<w:highlight w:val=\"yellow\"/>" : "") + "</w:rPr><w:t xml:space=\"preserve\">"
                + System.Security.SecurityElement.Escape(new string(cum.Where(ch => ch >= ' ').ToArray())) + "</w:t></w:r>");
            cum = "";
        };
        foreach (var d in ds)
        {
            // Dòng người dùng đã sửa thì không còn biết chữ nào đậm, lấy theo đa số
            var chu = d.Sua == null ? d.Ds : new List<Chu> { new Chu { S = d.Sua, Dam = d.Ds.Count(c => c.Dam) * 2 > d.Ds.Count, Nghieng = d.Ds.Count(c => c.Nghieng) * 2 > d.Ds.Count } };
            foreach (var c in chu.Where(c => c.S != ""))
            {
                bool cu = cum != "";
                if (c.Dam != dam || c.Nghieng != ng || c.Xem != xem) { if (cu) cum += " "; xong(); dam = c.Dam; ng = c.Nghieng; xem = c.Xem; cum = c.S; }
                else cum += (cu ? " " : "") + c.S;
            }
        }
        xong();
        return b.Append("</w:p>").ToString();
    }

    // Tên cơ quan, chức vụ thì giữa cột; danh sách nơi nhận thì thẳng mép trái
    static string CanhCot(List<Dong> c, double chu)
    {
        return c.Count >= 2 && c.Count(d => Math.Abs(d.X1 - c[c.Count / 2].X1) < 0.9 * chu) > 0.7 * c.Count && c.Max(d => d.X2) - c.Min(d => d.X2) > 2 * chu ? "" : GIUA;
    }

    const int RONG = 9354;
    static string MoBang(int[] rong, bool vien)
    {
        string n = "";
        if (vien) foreach (string c in "top left bottom right insideH insideV".Split(' ')) n += "<w:" + c + " w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>";
        return "<w:tbl><w:tblPr><w:tblW w:w=\"" + rong.Sum() + "\" w:type=\"dxa\"/>" + (vien ? "<w:tblBorders>" + n + "</w:tblBorders>" : "") + "<w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid>"
            + string.Concat(rong.Select(r => "<w:gridCol w:w=\"" + r + "\"/>")) + "</w:tblGrid>";
    }

    static string OBang(int rong, string them, string trong) { return "<w:tc><w:tcPr><w:tcW w:w=\"" + rong + "\" w:type=\"dxa\"/>" + them + "</w:tcPr>" + (trong == "" ? Doan(new List<Dong>(), "", 0) : trong) + "</w:tc>"; }

    static string VietBang(Bang g)
    {
        double tong = g.X[g.X.Length - 1] - g.X[0];
        var rong = Enumerable.Range(0, g.X.Length - 1).Select(i => (int)((g.X[i + 1] - g.X[i]) / tong * RONG)).ToArray();
        var b = new StringBuilder(MoBang(rong, true));
        for (int h = 0; h < g.Y.Length - 1; h++)
        {
            b.Append("<w:tr>");
            foreach (var o in g.O.Where(o => o.Hang <= h && h < o.Hang + o.SoHang).OrderBy(o => o.Cot))
            {
                string them = (o.SoCot > 1 ? "<w:gridSpan w:val=\"" + o.SoCot + "\"/>" : "") + (o.SoHang > 1 ? "<w:vMerge" + (h == o.Hang ? " w:val=\"restart\"" : "") + "/>" : "") + "<w:vAlign w:val=\"center\"/>";
                // Dòng xuống hàng vì ô hẹp thì nối lại, gạch đầu dòng thì giữ riêng
                var doan = new List<List<Dong>>();
                if (h == o.Hang) foreach (var d in o.Ds.Where(d => d.ToString() != "")) if (doan.Count == 0 || d.ToString()[0] == '-' || d.ToString()[0] == '+') doan.Add(new List<Dong> { d }); else doan[doan.Count - 1].Add(d);
                int trai = g.X[o.Cot], phai = g.X[o.Cot + o.SoCot];
                bool giua = o.Ds.Count > 0 && o.Ds.All(d => Math.Abs((d.X1 - trai) - (phai - d.X2)) < 0.12 * (phai - trai));
                b.Append(OBang(rong.Skip(o.Cot).Take(o.SoCot).Sum(), them, string.Concat(doan.Select(s => Doan(s, giua ? GIUA : "", 0)))));
            }
            b.Append("</w:tr>");
        }
        return b.Append("</w:tbl>").ToString();
    }

    public static void GhiDocx(string ra, List<Trang> trang)
    {
        var b = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>");
        foreach (var t in trang)            // không ngắt trang: ngắt trang của bản giấy không còn đúng khi định dạng lại
        {
            var than = t.Phan.Where(p => p.Than != null).SelectMany(p => p.Than).ToList();
            int le = Mep(than.Select(d => d.X1).OrderBy(v => v).ToList(), t.Rong), phai = -Mep(than.Select(d => -d.X2).OrderBy(v => v).ToList(), t.Rong);
            foreach (var p in t.Phan)
            {
                if (p.Than != null) { GhepDoan(p.Than, le, phai, t.Rong, b); continue; }
                if (p.Bang != null) b.Append(VietBang(p.Bang));
                else
                {
                    var rong = p.Cot.Count == 2 ? new[] { 3970, 5384 } : p.Cot.Select(c => RONG / p.Cot.Count).ToArray();
                    b.Append(MoBang(rong, false) + "<w:tr>" + string.Concat(p.Cot.Select((c, i) => OBang(rong[i], "", string.Concat(c.Where(d => d.ToString() != "").Select(d => Doan(new List<Dong> { d }, CanhCot(c, t.Chu), 0)))))) + "</w:tr></w:tbl>");
                }
                b.Append(Doan(new List<Dong>(), "", 0));
            }
        }
        b.Append("<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"851\" w:bottom=\"1134\" w:left=\"1701\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        const string PK = "http://schemas.openxmlformats.org/package/2006/", OD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", WM = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        var phan = new Dictionary<string, string> {
            { "[Content_Types].xml", "<Types xmlns=\"" + PK + "content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"" + WM + "document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"" + WM + "styles+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"" + WM + "settings+xml\"/></Types>" },
            { "_rels/.rels", "<Relationships xmlns=\"" + PK + "relationships\"><Relationship Id=\"r1\" Type=\"" + OD + "officeDocument\" Target=\"word/document.xml\"/></Relationships>" },
            { "word/_rels/document.xml.rels", "<Relationships xmlns=\"" + PK + "relationships\"><Relationship Id=\"r1\" Type=\"" + OD + "styles\" Target=\"styles.xml\"/><Relationship Id=\"r2\" Type=\"" + OD + "settings\" Target=\"settings.xml\"/></Relationships>" },
            // Không có dòng này thì Word mở ở chế độ tương thích
            { "word/settings.xml", "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat><w:docVars><w:docVar w:name=\"ND30DocAnh\" w:val=\"1\"/></w:docVars></w:settings>" },
            { "word/styles.xml", "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:eastAsia=\"Times New Roman\" w:cs=\"Times New Roman\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/><w:lang w:val=\"vi-VN\"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>" },
            { "word/document.xml", b.ToString() } };
        using (var f = new FileStream(ra, FileMode.Create))
        using (var z = new ZipArchive(f, ZipArchiveMode.Create))
            foreach (var p in phan)
                using (var g = new StreamWriter(z.CreateEntry(p.Key).Open(), new UTF8Encoding(false))) g.Write(p.Value);
    }
}

// Một file có một hoặc nhiều trang: ảnh thường, TIFF nhiều trang của máy scan, PDF
class Nguon : IDisposable
{
    readonly Bitmap anh; readonly PdfDocument pdf; readonly InMemoryRandomAccessStream kho;
    public readonly string Ten; public readonly int SoTrang;

    public Nguon(string tep)
    {
        Ten = Path.GetFileName(tep);
        if (!File.Exists(tep)) throw new Loi("Không tìm thấy file " + Ten + ".");
        if (Path.GetExtension(tep).ToLowerInvariant() == ".pdf")
        {
            try
            {
                kho = new InMemoryRandomAccessStream();
                using (var g = new DataWriter(kho.GetOutputStreamAt(0))) { g.WriteBytes(File.ReadAllBytes(tep)); Cho(g.StoreAsync()); }
                var o = PdfDocument.LoadFromStreamAsync(kho); Cho(o); pdf = o.GetResults();
            }
            // 0x8007052B: file PDF có mật khẩu
            catch (Exception e) { throw new Loi(e.HResult == unchecked((int)0x8007052B) ? Ten + " có mật khẩu. Mở bằng chương trình đọc PDF, in ra PDF mới không mật khẩu rồi chọn lại." : "Không mở được " + Ten + ". File có thể hỏng hoặc không phải PDF."); }
            SoTrang = (int)pdf.PageCount;
            return;
        }
        try { anh = new Bitmap(tep); }
        catch (ArgumentException) { throw new Loi("Không mở được " + Ten + ". Chỉ nhận PDF và ảnh JPG, PNG, BMP, TIFF. Ảnh HEIC của iPhone cần đổi sang JPG trước."); }
        SoTrang = anh.RawFormat.Guid == ImageFormat.Tiff.Guid ? anh.GetFrameCount(FrameDimension.Page) : 1;
    }

    public Bitmap Lay(int i)
    {
        Bitmap b;
        if (pdf != null)
        {
            using (var p = pdf.GetPage((uint)i))
            {
                double k = Nan.CAO / Math.Max(p.Size.Width, p.Size.Height);
                return VePdf.Ve(p, Math.Max(1, (int)(p.Size.Width * k)), Math.Max(1, (int)(p.Size.Height * k)));
            }
        }
        if (SoTrang > 1) anh.SelectActiveFrame(FrameDimension.Page, i);
        if (anh.Width < 600 || anh.Height < 400) throw new Loi("Ảnh " + Ten + " quá nhỏ, chữ sẽ không đọc được. Chụp lại gần hơn hoặc scan 200 dpi trở lên.");
        if ((long)anh.Width * anh.Height > 120000000) throw new Loi("Ảnh " + Ten + " quá lớn. Giảm cỡ ảnh rồi thử lại.");
        b = new Bitmap(anh);
        // Điện thoại ghi hướng chụp vào EXIF chứ không xoay ảnh
        if (anh.PropertyIdList.Contains(0x112))
        {
            int h = anh.GetPropertyItem(0x112).Value[0];
            if (h == 3) b.RotateFlip(RotateFlipType.Rotate180FlipNone);
            if (h == 6) b.RotateFlip(RotateFlipType.Rotate90FlipNone);
            if (h == 8) b.RotateFlip(RotateFlipType.Rotate270FlipNone);
        }
        return b;
    }

    static void Cho(IAsyncInfo i)
    {
        while (i.Status == AsyncStatus.Started) System.Threading.Thread.Sleep(3);
        if (i.Status != AsyncStatus.Completed) throw i.ErrorCode;
    }

    public void Dispose()
    {
        if (anh != null) anh.Dispose();
        if (pdf != null) Marshal.FinalReleaseComObject(pdf);
        if (kho != null) kho.Dispose();
    }
}
