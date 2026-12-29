// "Ảnh thành văn bản": đọc ảnh chụp hoặc scan văn bản in, cho dò lại từng dòng cạnh ảnh gốc, rồi mở trong Word. Không dùng mạng.
//   DocAnh.exe                              chọn ảnh bằng hộp thoại
//   DocAnh.exe anh1.jpg anh2.jpg            đọc luôn các ảnh đó, là khi kéo ảnh thả vào biểu tượng
//   DocAnh.exe --ra kq.docx anh1.jpg ...    không mở cửa sổ, dùng để thử: 0 là xong, 1 là lỗi, lời báo ở kq.docx.loi.txt
//   DocAnh.exe --loi-tat                    đặt biểu tượng lên màn hình nền, bộ cài gọi một lần
// Là chương trình riêng, add-in không gọi: macro mà tự chạy chương trình khác thì phần mềm diệt virus chặn cả add-in.
// Viết theo C# 5 vì biên dịch bằng csc.exe có sẵn trong Windows.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

class Loi : Exception { public Loi(string s) : base(s) { } }

class Chu { public string S; public double Diem; public int X1, Y1, X2, Y2; }

class Dong
{
    public List<Chu> Ds = new List<Chu>();
    public string Sua;               // chữ người dùng đã sửa khi dò lại
    public Bitmap Anh;
    public string Nghi;
    public int X1 { get { return Ds.Min(c => c.X1); } }
    public int X2 { get { return Ds.Max(c => c.X2); } }
    public int Y1 { get { return Ds.Min(c => c.Y1); } }
    public int Y2 { get { return Ds.Max(c => c.Y2); } }
    public int Giua { get { return (X1 + X2) / 2; } }
    public int Cao { get { return Y2 - Y1; } }
    public override string ToString() { return Sua ?? string.Join(" ", Ds.Select(c => c.S)); }
}

// Một đoạn văn, hoặc một bảng hai cột khi Trai khác null
class Khoi { public string S; public bool CanGiua; public List<string> Trai, Phai; }

class Trang { public List<Dong> Ds; public int Rong; }

class Anh { public byte[] P; public int W, H; public Anh(int w, int h) { W = w; H = h; P = new byte[w * h]; } }

static class DocAnh
{
    const int CAO = 3508;            // A4 ở 300 dpi, cỡ Tesseract đọc tốt nhất
    const int TOI_DA = 50;           // số ảnh một lần

    [STAThread]
    static int Main(string[] a)
    {
        bool im = a.Length > 1 && a[0] == "--ra";
        try
        {
            if (a.Length == 1 && a[0] == "--loi-tat") { LoiTat.Dat(); return 0; }
            if (im) { GhiDocx(a[1], Doc(a.Skip(2).ToArray())); return 0; }
            SetProcessDPIAware();
            Application.EnableVisualStyles();
            string[] tep = a;
            if (tep.Length == 0)
                using (var h = new OpenFileDialog { Title = "Chọn ảnh văn bản. Nhiều trang thì đặt tên file theo thứ tự", Multiselect = true, Filter = "Ảnh|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff" })
                {
                    if (h.ShowDialog() != DialogResult.OK) return 0;
                    tep = h.FileNames;
                }
            Array.Sort(tep, StrCmpLogicalW);                                 // trang 2 đứng trước trang 10
            Application.Run(new CuaSo(tep));
            return 0;
        }
        catch (Exception e)
        {
            if (im) try { File.WriteAllText(a[1] + ".loi.txt", LoiBao(e), Encoding.UTF8); } catch (Exception) { }
            else if (a.Length != 1 || a[0] != "--loi-tat") MessageBox.Show(LoiBao(e), "Ảnh thành văn bản", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 1;
        }
    }

    [DllImport("user32.dll")]
    static extern bool SetProcessDPIAware();
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    static extern int StrCmpLogicalW(string a, string b);

    public static string LoiBao(Exception e)
    {
        var g = e is AggregateException ? ((AggregateException)e).Flatten().InnerExceptions[0] : e;
        return g is Loi ? g.Message : "Không làm xong được: " + g.Message;
    }

    // Ghi cạnh ảnh, không ghi đè file đã có. Thư mục của ảnh không cho ghi thì để vào Documents.
    public static string GhiCanhAnh(string anh, List<Trang> trang)
    {
        try { return GhiMoi(Path.GetDirectoryName(Path.GetFullPath(anh)), anh, trang); }
        catch (UnauthorizedAccessException) { return GhiMoi(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), anh, trang); }
    }

    static string GhiMoi(string thuMuc, string anh, List<Trang> trang)
    {
        string goc = Path.Combine(thuMuc, Path.GetFileNameWithoutExtension(anh) + "-van-ban"), s = goc + ".docx";
        for (int i = 2; File.Exists(s); i++) s = goc + "-" + i + ".docx";
        GhiDocx(s, trang);
        return s;
    }

    public static List<Trang> Doc(string[] tep)
    {
        if (tep.Length == 0) throw new Loi("Chưa chọn ảnh nào.");
        if (tep.Length > TOI_DA) throw new Loi("Mỗi lần chỉ đọc tối đa " + TOI_DA + " ảnh.");
        string exe = TimBoDoc();
        string tam = Path.Combine(Path.GetTempPath(), "nd30-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tam);
        try
        {
            var trang = new Trang[tep.Length];
            // Ảnh lớn tốn nhiều bộ nhớ nên không chạy quá ba trang một lúc
            var muc = new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Math.Min(3, Environment.ProcessorCount / 2)) };
            Parallel.For(0, tep.Length, muc, i =>
            {
                string png = Path.Combine(tam, i + ".png");
                int w = LamSach(tep[i], png);
                var ds = DocTsv(ChayBoDoc(exe, png));
                if (ds.Count == 0) throw new Loi("Không thấy chữ trong ảnh " + Path.GetFileName(tep[i]) + ". Kiểm tra ảnh có bị xoay ngang hoặc quá mờ không.");
                ChuanBiDo(ds, png);
                trang[i] = new Trang { Ds = ds, Rong = w };
            });
            return trang.ToList();
        }
        finally { try { Directory.Delete(tam, true); } catch (IOException) { } }
    }

    // ---------- Tesseract ----------
    static string TimBoDoc()
    {
        string day = AppDomain.CurrentDomain.BaseDirectory;
        string exe = new[] { Path.Combine(day, "tesseract", "tesseract.exe"),
                      Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Tesseract-OCR", "tesseract.exe") }.FirstOrDefault(File.Exists);
        if (exe == null || !File.Exists(Path.Combine(day, "tessdata", "vie.traineddata")))
            throw new Loi("Thiếu bộ đọc chữ. Cài lại ND30 bản đầy đủ rồi thử lại.");
        return exe;
    }

    // Ảnh đưa qua stdin và tessdata là đường dẫn tương đối, để không phải đưa đường dẫn có dấu vào lệnh
    static string ChayBoDoc(string exe, string png)
    {
        var p = new ProcessStartInfo(exe, "stdin stdout --tessdata-dir tessdata -l vie --dpi 300 --psm 3 -c tessedit_create_tsv=1")
        {
            UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = AppDomain.CurrentDomain.BaseDirectory, RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true, StandardOutputEncoding = Encoding.UTF8
        };
        p.EnvironmentVariables["OMP_THREAD_LIMIT"] = "1";
        using (var t = Process.Start(p))
        {
            var chu = t.StandardOutput.ReadToEndAsync();
            var loi = t.StandardError.ReadToEndAsync();
            try { using (var vao = t.StandardInput.BaseStream) using (var f = File.OpenRead(png)) f.CopyTo(vao); }
            catch (IOException) { }            // bộ đọc thoát sớm: lý do nằm ở mã thoát bên dưới
            if (!t.WaitForExit(120000)) { t.Kill(); throw new Loi("Đọc ảnh quá lâu nên đã dừng. Thử ảnh rõ hơn."); }
            if (t.ExitCode != 0) throw new Loi("Bộ đọc chữ báo lỗi: " + loi.Result.Trim());
            return chu.Result;
        }
    }

    static List<Dong> DocTsv(string tsv)
    {
        var kq = new List<Dong>();
        string cu = "";
        foreach (string hang in tsv.Split('\n').Skip(1))
        {
            var c = hang.TrimEnd('\r').Split('\t');
            if (c.Length < 12 || c[0] != "5") continue;
            string s = c[11].Trim().Normalize(NormalizationForm.FormC).Replace('\u00D0', '\u0110');     // Ð của tiếng Iceland nhìn giống Đ
            double diem = double.Parse(c[10], CultureInfo.InvariantCulture);
            if (s == "" || (diem < 60 && !s.Any(char.IsLetterOrDigit))) continue;
            int x = int.Parse(c[6]), y = int.Parse(c[7]);
            var chu = new Chu { S = s, Diem = diem, X1 = x, Y1 = y, X2 = x + int.Parse(c[8]), Y2 = y + int.Parse(c[9]) };
            string khoa = c[2] + "." + c[3] + "." + c[4];
            // Khoảng trắng rộng gấp mấy lần chiều cao chữ là sang cột khác
            if (khoa != cu || chu.X1 - kq[kq.Count - 1].X2 > 2.5 * kq[kq.Count - 1].Cao) kq.Add(new Dong());
            cu = khoa;
            kq[kq.Count - 1].Ds.Add(chu);
        }
        // Chỉ bỏ mẩu một hai ký tự đọc rất kém, là vết bẩn. Từ ba ký tự trở lên thì giữ và tô vàng: có dòng "Nơi nhận:" bị chấm 0 điểm.
        return kq.Where(d => d.Ds.Max(c => c.Diem) >= 50 ? d.ToString().Any(char.IsLetterOrDigit) : d.ToString().Count(char.IsLetterOrDigit) > 2).OrderBy(d => d.Y1 + d.Y2).ToList();
    }

    // Tesseract hay chắc chắn cả khi đọc sai dấu, nên ngoài điểm còn xét số và vài chữ hay nhầm
    static readonly HashSet<string> SauDe = new HashSet<string>("nghị xuất án tài cương ra cập cao phòng mục bạt cử thi bài đạt tên thám".Split(' '));
    static readonly HashSet<string> HayNham = new HashSet<string>("kiềm thề tồng bán phú chí ĐÓC TÍNH TRƯỚNG".Split(' '));

    // Cắt ảnh và tìm chữ nghi sai của từng dòng
    static void ChuanBiDo(List<Dong> ds, string png)
    {
        using (var anh = new Bitmap(png))
            foreach (var d in ds)
            {
                var nghi = new List<string>();
                for (int i = 0; i < d.Ds.Count; i++)
                {
                    string s = d.Ds[i].S, sau = i + 1 < d.Ds.Count ? d.Ds[i + 1].S.ToLower().Trim(',', '.', ';') : "";
                    if (d.Ds[i].Diem < 80 || s.Any(char.IsDigit) || HayNham.Contains(s.Trim(',', '.', ';')) || (s.ToLower() == "đề" && sau != "" && !SauDe.Contains(sau))) nghi.Add(s);
                }
                d.Nghi = string.Join(", ", nghi);
                var o = Rectangle.Intersect(new Rectangle(0, 0, anh.Width, anh.Height), Rectangle.FromLTRB(d.X1 - 20, d.Y1 - 14, d.X2 + 20, d.Y2 + 14));
                d.Anh = new Bitmap(o.Width / 2 + 1, o.Height / 2 + 1, PixelFormat.Format24bppRgb);
                using (var g = Graphics.FromImage(d.Anh))
                {
                    g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    g.DrawImage(anh, new Rectangle(0, 0, d.Anh.Width, d.Anh.Height), o, GraphicsUnit.Pixel);
                }
            }
    }

    // ---------- Xếp dòng thành đoạn và cột ----------
    static List<Khoi> XepTrang(List<Dong> ds, int w)
    {
        var kq = new List<Khoi>();
        var than = new List<Dong>();
        for (int i = 0; i < ds.Count; )
        {
            List<Dong> trai, phai;
            int n = HaiCot(ds, i, w, out trai, out phai);
            if (n == 0) { than.Add(ds[i++]); continue; }
            GhepDoan(than, w, kq);
            than.Clear();
            kq.Add(new Khoi { Trai = trai.Select(d => d.ToString()).ToList(), Phai = phai.Select(d => d.ToString()).ToList() });
            i += n;
        }
        GhepDoan(than, w, kq);
        return kq;
    }

    // Số dòng liền nhau kể từ i nằm gọn trong hai cột, 0 là không phải
    static int HaiCot(List<Dong> ds, int i, int w, out List<Dong> trai, out List<Dong> phai)
    {
        trai = new List<Dong>(); phai = new List<Dong>();
        if (i + 1 >= ds.Count) return 0;
        Dong a = ds[i], b = ds[i + 1];
        if (Math.Min(a.Y2, b.Y2) - Math.Max(a.Y1, b.Y1) < 0.3 * Math.Min(a.Cao, b.Cao)) return 0;         // phải ngang nhau
        if (a.X1 > b.X1) { var t = a; a = b; b = t; }
        if (b.X1 - a.X2 < w * 0.02) return 0;
        trai.Add(a); phai.Add(b);
        int n = 2;
        for (; i + n < ds.Count; n++)
        {
            var d = ds[i + n];
            if (d.X2 < phai.Min(x => x.X1) && HopCot(trai, d, w * 0.05, w * 0.02)) trai.Add(d);
            else if (d.X1 > trai.Max(x => x.X2) && HopCot(phai, d, w * 0.05, 0)) phai.Add(d);
            else break;
        }
        return n;
    }

    // Cột phải chỉ so điểm giữa, vì tên loại ở giữa trang có thể gần thẳng mép trái với Quốc hiệu
    static bool HopCot(List<Dong> cot, Dong d, double lechGiua, double lech)
    {
        return cot.Any(x => Math.Abs(x.Giua - d.Giua) < lechGiua || Math.Abs(x.X1 - d.X1) < lech);
    }

    static void GhepDoan(List<Dong> ds, int w, List<Khoi> kq)
    {
        if (ds.Count == 0) return;
        int le = ds.Min(d => d.X1), lePhai = ds.Max(d => d.X2);
        Dong truoc = null;
        foreach (var d in ds)
        {
            bool giua = Math.Abs(d.Giua - (le + lePhai) / 2) < w * 0.025 && d.X1 - le > w * 0.09;
            bool moi = truoc == null || giua || kq[kq.Count - 1].CanGiua
                || d.X1 - le > w * 0.025                                     // thụt đầu dòng
                || lePhai - truoc.X2 > w * 0.12                             // dòng trên dừng sớm
                || d.Y1 - truoc.Y2 > 1.3 * Math.Max(d.Cao, truoc.Cao);
            if (moi) kq.Add(new Khoi { S = d.ToString(), CanGiua = giua });
            else kq[kq.Count - 1].S += " " + d;
            truoc = d;
        }
    }

    // ---------- Làm sạch ảnh ----------
    // Trả về bề rộng ảnh đã ghi
    static int LamSach(string tep, string png)
    {
        Anh a = Mo(tep);
        a = BoBong(a);
        a = XoayVaCo(a, TimGoc(a), (double)CAO / Math.Max(a.H, a.W * 1.2));
        using (var b = new Bitmap(a.W, a.H, PixelFormat.Format8bppIndexed))
        {
            var bang = b.Palette;
            for (int i = 0; i < 256; i++) bang.Entries[i] = Color.FromArgb(i, i, i);
            b.Palette = bang;
            var d = b.LockBits(new Rectangle(0, 0, a.W, a.H), ImageLockMode.WriteOnly, b.PixelFormat);
            for (int y = 0; y < a.H; y++) Marshal.Copy(a.P, y * a.W, d.Scan0 + y * d.Stride, a.W);
            b.UnlockBits(d);
            b.Save(png, ImageFormat.Png);
        }
        return a.W;
    }

    static Anh Mo(string tep)
    {
        string ten = Path.GetFileName(tep);
        if (!File.Exists(tep)) throw new Loi("Không tìm thấy ảnh " + ten + ".");
        Bitmap b;
        try { b = new Bitmap(tep); }
        catch (ArgumentException) { throw new Loi("Không mở được " + ten + ". Chỉ nhận ảnh JPG, PNG, BMP, TIFF. Ảnh HEIC của iPhone cần đổi sang JPG trước."); }
        using (b)
        {
            if (b.Width < 600 || b.Height < 600) throw new Loi("Ảnh " + ten + " quá nhỏ, chữ sẽ không đọc được. Chụp lại gần hơn hoặc scan 200 dpi trở lên.");
            if ((long)b.Width * b.Height > 120000000) throw new Loi("Ảnh " + ten + " quá lớn. Giảm cỡ ảnh rồi thử lại.");
            // Điện thoại ghi hướng chụp vào EXIF chứ không xoay ảnh
            if (b.PropertyIdList.Contains(0x112))
            {
                int h = b.GetPropertyItem(0x112).Value[0];
                if (h == 3) b.RotateFlip(RotateFlipType.Rotate180FlipNone);
                if (h == 6) b.RotateFlip(RotateFlipType.Rotate90FlipNone);
                if (h == 8) b.RotateFlip(RotateFlipType.Rotate270FlipNone);
            }
            int k = Math.Max(1, b.Height / CAO);                             // ảnh quá lớn thì gộp k x k điểm
            var a = new Anh(b.Width / k, b.Height / k);
            // Vẽ lên nền trắng để PNG trong suốt không thành nền đen
            using (var v = new Bitmap(b.Width, b.Height, PixelFormat.Format24bppRgb))
            {
                using (var g = Graphics.FromImage(v)) { g.Clear(Color.White); g.DrawImage(b, 0, 0, b.Width, b.Height); }
                var d = v.LockBits(new Rectangle(0, 0, v.Width, v.Height), ImageLockMode.ReadOnly, v.PixelFormat);
                var hang = new byte[d.Stride];
                var tong = new int[a.W];
                for (int y = 0; y < a.H; y++)
                {
                    Array.Clear(tong, 0, a.W);
                    for (int j = 0; j < k; j++)
                    {
                        Marshal.Copy(d.Scan0 + (y * k + j) * d.Stride, hang, 0, hang.Length);
                        for (int x = 0; x < a.W * k; x++) tong[x / k] += (hang[3 * x] * 29 + hang[3 * x + 1] * 150 + hang[3 * x + 2] * 77) >> 8;
                    }
                    for (int x = 0; x < a.W; x++) a.P[y * a.W + x] = (byte)Math.Min(255, tong[x] / (k * k));
                }
                v.UnlockBits(d);
            }
            return a;
        }
    }

    // Nền giấy là chỗ sáng nhất quanh mỗi điểm. Chia cho nền thì bóng tối và ánh vàng mất đi.
    static Anh BoBong(Anh a)
    {
        const int O = 8;
        int w = (a.W + O - 1) / O, h = (a.H + O - 1) / O;
        var tong = new int[w * h]; var dem = new int[w * h];
        for (int y = 0; y < a.H; y++) for (int x = 0; x < a.W; x++) { int i = y / O * w + x / O; tong[i] += a.P[y * a.W + x]; dem[i]++; }
        var n = new double[w * h];
        for (int i = 0; i < n.Length; i++) n[i] = (double)tong[i] / dem[i];
        n = Quet(n, w, h, 4, true);
        n = Quet(Quet(n, w, h, 5, false), w, h, 5, false);
        var kq = new Anh(a.W, a.H);
        Parallel.For(0, a.H, y =>
        {
            double fy = Math.Max(0, Math.Min(h - 1.001, (y - O / 2.0) / O)); int y0 = (int)fy; double ty = fy - y0; int y1 = Math.Min(h - 1, y0 + 1);
            for (int x = 0; x < a.W; x++)
            {
                double fx = Math.Max(0, Math.Min(w - 1.001, (x - O / 2.0) / O)); int x0 = (int)fx; double tx = fx - x0; int x1 = Math.Min(w - 1, x0 + 1);
                double nen = (n[y0 * w + x0] * (1 - tx) + n[y0 * w + x1] * tx) * (1 - ty) + (n[y1 * w + x0] * (1 - tx) + n[y1 * w + x1] * tx) * ty;
                kq.P[y * a.W + x] = (byte)Math.Min(255, a.P[y * a.W + x] * 255 / Math.Max(1, nen));
            }
        });
        return kq;
    }

    // Lấy lớn nhất hoặc trung bình trong cửa sổ bán kính r, ngang rồi dọc
    static double[] Quet(double[] n, int w, int h, int r, bool lon)
    {
        for (int huong = 0; huong < 2; huong++)
        {
            var k = new double[n.Length];
            int buoc = huong == 0 ? 1 : w, dai = huong == 0 ? w : h;
            for (int i = 0; i < n.Length; i++)
            {
                int vt = huong == 0 ? i % w : i / w; double t = 0; int c = 0;
                for (int j = Math.Max(-r, -vt); j <= Math.Min(r, dai - 1 - vt); j++) { double v = n[i + j * buoc]; t = lon ? Math.Max(t, v) : t + v; c++; }
                k[i] = lon ? t : t / c;
            }
            n = k;
        }
        return n;
    }

    // Góc mà các dòng chữ nằm ngang nhất: mật độ mực theo hàng thay đổi mạnh nhất
    static double TimGoc(Anh a)
    {
        int k = Math.Max(1, a.H / 1200);
        var xs = new List<int>(); var ys = new List<int>();
        // Bỏ 5% quanh mép vì mép giấy và mặt bàn không phải chữ
        for (int y = a.H / 20; y < a.H * 19 / 20; y += k) for (int x = a.W / 20; x < a.W * 19 / 20; x += k) if (a.P[y * a.W + x] < 140) { xs.Add(x / k); ys.Add(y / k); }
        if (xs.Count < 200) return 0;
        Func<double, double> diem = g =>
        {
            double s = Math.Sin(g * Math.PI / 180), c = Math.Cos(g * Math.PI / 180); int lech = (int)(a.W / k * Math.Abs(s)) + 2;
            var hang = new int[a.H / k + 2 * lech + 4];
            for (int i = 0; i < xs.Count; i++) hang[(int)(ys[i] * c - xs[i] * s) + lech]++;
            double t = 0;
            for (int i = 1; i < hang.Length; i++) { double d = hang[i] - hang[i - 1]; t += d * d; }
            return t;
        };
        double tot = Enumerable.Range(-20, 41).Select(i => i * 0.5).OrderByDescending(diem).First();
        return Enumerable.Range(-5, 11).Select(i => tot + i * 0.1).OrderByDescending(diem).First();
    }

    static Anh XoayVaCo(Anh a, double goc, double co)
    {
        co = Math.Min(co, 3);
        double s = Math.Sin(goc * Math.PI / 180), c = Math.Cos(goc * Math.PI / 180);
        var kq = new Anh((int)(a.W * co), (int)(a.H * co));
        Parallel.For(0, kq.H, y =>
        {
            for (int x = 0; x < kq.W; x++)
            {
                double u = (x - kq.W / 2.0) / co, v = (y - kq.H / 2.0) / co;
                double fx = u * c - v * s + a.W / 2.0, fy = u * s + v * c + a.H / 2.0;
                int x0 = (int)Math.Floor(fx), y0 = (int)Math.Floor(fy);
                byte p = 255;
                if (x0 >= 0 && y0 >= 0 && x0 < a.W - 1 && y0 < a.H - 1)
                {
                    double tx = fx - x0, ty = fy - y0; int i = y0 * a.W + x0;
                    p = (byte)((a.P[i] * (1 - tx) + a.P[i + 1] * tx) * (1 - ty) + (a.P[i + a.W] * (1 - tx) + a.P[i + a.W + 1] * tx) * ty + 0.5);
                }
                kq.P[y * kq.W + x] = p;
            }
        });
        return kq;
    }

    // ---------- Ghi file Word ----------
    static string Doan(string s, bool giua)
    {
        var sach = new string(s.Where(ch => ch >= ' ').ToArray());
        return "<w:p><w:pPr><w:spacing w:after=\"" + (giua ? 0 : 120) + "\"/>" + (giua ? "<w:jc w:val=\"center\"/>" : "<w:ind w:firstLine=\"567\"/><w:jc w:val=\"both\"/>")
            + "</w:pPr><w:r><w:t xml:space=\"preserve\">" + System.Security.SecurityElement.Escape(sach) + "</w:t></w:r></w:p>";
    }

    static void GhiDocx(string ra, List<Trang> trang)
    {
        var b = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>");
        foreach (var t in trang)            // không ngắt trang: ngắt trang của bản giấy không còn đúng khi định dạng lại
            foreach (var k in XepTrang(t.Ds.Where(x => x.ToString() != "").ToList(), t.Rong))
            {
                if (k.Trai == null) { b.Append(Doan(k.S, k.CanGiua)); continue; }
                b.Append("<w:tbl><w:tblPr><w:tblW w:w=\"9354\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3970\"/><w:gridCol w:w=\"5384\"/></w:tblGrid><w:tr>");
                foreach (var c in new[] { k.Trai, k.Phai })
                    b.Append("<w:tc><w:tcPr><w:tcW w:w=\"" + (c == k.Trai ? 3970 : 5384) + "\" w:type=\"dxa\"/></w:tcPr>" + string.Concat(c.Select(s => Doan(s, true))) + "</w:tc>");
                b.Append("</w:tr></w:tbl>" + Doan("", true));
            }
        b.Append("<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"851\" w:bottom=\"1134\" w:left=\"1701\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        const string PK = "http://schemas.openxmlformats.org/package/2006/", OD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", WM = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        var phan = new Dictionary<string, string> {
            { "[Content_Types].xml", "<Types xmlns=\"" + PK + "content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"" + WM + "document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"" + WM + "styles+xml\"/></Types>" },
            { "_rels/.rels", "<Relationships xmlns=\"" + PK + "relationships\"><Relationship Id=\"r1\" Type=\"" + OD + "officeDocument\" Target=\"word/document.xml\"/></Relationships>" },
            { "word/_rels/document.xml.rels", "<Relationships xmlns=\"" + PK + "relationships\"><Relationship Id=\"r1\" Type=\"" + OD + "styles\" Target=\"styles.xml\"/></Relationships>" },
            { "word/styles.xml", "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:eastAsia=\"Times New Roman\" w:cs=\"Times New Roman\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/><w:lang w:val=\"vi-VN\"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>" },
            { "word/document.xml", b.ToString() } };
        using (var f = new FileStream(ra, FileMode.Create))
        using (var z = new ZipArchive(f, ZipArchiveMode.Create))
            foreach (var p in phan)
                using (var g = new StreamWriter(z.CreateEntry(p.Key).Open(), new UTF8Encoding(false))) g.Write(p.Value);
    }
}

// Cửa sổ dò lại: mỗi dòng một hàng, trái là ảnh gốc, phải là chữ đọc được, sửa thẳng trong ô
class CuaSo : Form
{
    readonly string[] tep;
    List<Trang> trang;
    readonly DataGridView bang = new DataGridView();
    readonly Label loi = new Label();
    readonly CheckBox chiNghi = new CheckBox();
    readonly Button mo = new Button(), thoi = new Button();

    public CuaSo(string[] tep)
    {
        this.tep = tep;
        Text = "Ảnh thành văn bản";
        Font = new Font("Segoe UI", 10);
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(1120, 680);
        MinimumSize = new Size(760, 420);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.White;

        loi.Dock = DockStyle.Top; loi.Height = 54; loi.Padding = new Padding(14, 8, 14, 0);
        loi.Text = "Đang đọc " + tep.Length + " ảnh, mỗi trang vài giây…";
        var duoi = new Panel { Dock = DockStyle.Bottom, Height = 56 };
        chiNghi.Text = "Chỉ hiện dòng có chữ &nghi sai"; chiNghi.SetBounds(14, 14, 300, 28); chiNghi.Enabled = false;
        mo.Text = "&Mở trong Word"; mo.SetBounds(850, 11, 150, 34); mo.Anchor = AnchorStyles.Top | AnchorStyles.Right; mo.Enabled = false;
        mo.BackColor = Color.FromArgb(29, 75, 143); mo.ForeColor = Color.White; mo.FlatStyle = FlatStyle.Flat;
        thoi.Text = "Đóng"; thoi.SetBounds(1010, 11, 96, 34); thoi.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        duoi.Size = new Size(1120, 56);
        duoi.Controls.AddRange(new Control[] { chiNghi, mo, thoi });

        bang.Dock = DockStyle.Fill; bang.BackgroundColor = Color.White; bang.BorderStyle = BorderStyle.None;
        bang.AllowUserToAddRows = bang.AllowUserToDeleteRows = bang.AllowUserToResizeRows = false;
        bang.RowHeadersVisible = false; bang.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize; bang.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        bang.EditMode = DataGridViewEditMode.EditOnEnter; bang.GridColor = Color.FromArgb(226, 230, 236);
        bang.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Trang", ReadOnly = true, FillWeight = 6 });
        bang.Columns.Add(new DataGridViewImageColumn { HeaderText = "Ảnh gốc", ImageLayout = DataGridViewImageCellLayout.Zoom, FillWeight = 42 });
        bang.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Chữ đọc được, bấm vào để sửa", FillWeight = 38 });
        bang.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Xem kỹ", ReadOnly = true, FillWeight = 14 });
        foreach (DataGridViewColumn c in bang.Columns) { c.SortMode = DataGridViewColumnSortMode.NotSortable; c.DefaultCellStyle.WrapMode = DataGridViewTriState.True; }
        Controls.Add(bang); Controls.Add(duoi); Controls.Add(loi);

        chiNghi.CheckedChanged += (o, e) => { bang.EndEdit(); bang.CurrentCell = null; foreach (DataGridViewRow r in bang.Rows) r.Visible = !chiNghi.Checked || ((Dong)r.Tag).Nghi != ""; };
        bang.CellEndEdit += (o, e) => { var r = bang.Rows[e.RowIndex]; ((Dong)r.Tag).Sua = ("" + r.Cells[2].Value).Trim(); };
        mo.Click += (o, e) => MoWord();
        thoi.Click += (o, e) => Close();
        Shown += (o, e) => Task.Factory.StartNew(() => DocAnh.Doc(tep)).ContinueWith(t => Hien(t), TaskScheduler.FromCurrentSynchronizationContext());
    }

    void Hien(Task<List<Trang>> t)
    {
        if (t.Exception != null)
        {
            string s = DocAnh.LoiBao(t.Exception);
            if (IsDisposed) return;
            MessageBox.Show(this, s, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            Close();
            return;
        }
        if (IsDisposed) return;
        trang = t.Result;
        bang.RowTemplate.MinimumHeight = (int)(46 * HeSo());
        bang.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        for (int i = 0; i < trang.Count; i++)
            foreach (var d in trang[i].Ds)
            {
                var r = bang.Rows[bang.Rows.Add(i + 1, d.Anh, d.ToString(), d.Nghi)];
                r.Tag = d;
                if (d.Nghi != "") r.Cells[3].Style.BackColor = Color.FromArgb(255, 244, 214);
            }
        loi.Text = "Dò từng dòng với ảnh, nhất là số, ngày tháng, tên người. Máy hay nhầm dấu và có chỗ sai mà không biết là sai.\nDòng nào thừa thì xóa trắng. Xong thì bấm Mở trong Word, rồi bấm Xử lý văn bản trên tab Thể thức.";
        mo.Enabled = chiNghi.Enabled = true;
        bang.CurrentCell = bang.Rows[0].Cells[2];
        bang.Focus();
    }

    float HeSo() { using (var g = CreateGraphics()) return g.DpiX / 96; }

    void MoWord()
    {
        bang.EndEdit();
        try
        {
            string f = DocAnh.GhiCanhAnh(tep[0], trang);
            // Máy có WPS thì file .docx có thể mở bằng WPS, mà tab Thể thức chỉ có trong Word
            try { Process.Start("winword.exe", "\"" + f + "\""); }
            catch (System.ComponentModel.Win32Exception) { Process.Start(f); }
            Close();
        }
        catch (Exception e) { MessageBox.Show(this, DocAnh.LoiBao(e), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }
}

// Lối tắt trên màn hình nền. Dùng IShellLink vì cách của Windows Script Host hỏng khi đường dẫn có dấu.
static class LoiTat
{
    [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
    class ShellLink { }

    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("000214F9-0000-0000-C000-000000000046")]
    interface IShellLinkW
    {
        void GetPath(IntPtr s, int n, IntPtr f, uint c); void GetIDList(out IntPtr p); void SetIDList(IntPtr p); void GetDescription(IntPtr s, int n);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string s); void GetWorkingDirectory(IntPtr s, int n);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string s); void GetArguments(IntPtr s, int n); void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetHotkey(out short k); void SetHotkey(short k); void GetShowCmd(out int c); void SetShowCmd(int c); void GetIconLocation(IntPtr s, int n, out int i);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string s, int i); void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string s, uint r);
        void Resolve(IntPtr h, uint f); void SetPath([MarshalAs(UnmanagedType.LPWStr)] string s);
    }

    public static void Dat()
    {
        var l = (IShellLinkW)new ShellLink();
        l.SetPath(Application.ExecutablePath);
        l.SetWorkingDirectory(Path.GetDirectoryName(Application.ExecutablePath));
        l.SetDescription("Đọc ảnh chụp, ảnh scan thành văn bản Word");
        ((System.Runtime.InteropServices.ComTypes.IPersistFile)l).Save(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Ảnh thành văn bản.lnk"), true);
    }
}
