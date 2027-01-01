// Từ ảnh chụp hay scan ra trang phẳng, chữ thẳng hàng: tìm tờ giấy, bỏ bóng, tách mực màu, xoay, nắn cong.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

class Anh { public byte[] P; public int W, H; public Anh(int w, int h) { W = w; H = h; P = new byte[w * h]; } }

class Khung { public int X1, Y1, X2, Y2, Dem; public int Cao { get { return Y2 - Y1; } } public int Rong { get { return X2 - X1; } } public double Giua { get { return (X1 + X2) / 2.0; } } }

// Du: đủ mọi nét, để cắt ảnh cho người dùng dò. In: đã bỏ mực xanh và dấu đỏ, để máy đọc.
class TrangPhang { public Anh Du, In; public double Chu; }

delegate void Phep(double x, double y, out double u, out double v);

static class Nan
{
    public const int NGUONG = 165, CAO = 3508;            // A4 ở 300 dpi

    public static TrangPhang Lam(Bitmap b)
    {
        Anh[] k = BaKenh(b);
        var goc = Xam(k);
        for (int i = 0; i < 3; i++) k[i] = BoBong(k[i]);
        LamDam(k);
        Anh du = Xam(k), chuIn = BoMau(k, du);

        double w = du.W, h = du.H;
        Phep f = (double x, double y, out double u, out double v) => { u = x; v = y; };
        Anh ngoai; var giay = TimGiay(goc, out ngoai);
        if (giay != null && ChuNamTrong(du, giay))
        {
            f = PhoiCanh(giay, out w, out h);
            for (int i = 0; i < ngoai.P.Length; i++) if (ngoai.P[i] != 0) du.P[i] = chuIn.P[i] = 255;
        }
        double co = Math.Min(3, CAO / Math.Max(h, w * 1.2));
        f = Co(f, co); w *= co; h *= co;
        Anh t = Lay(chuIn, w, h, f);
        double nghieng = TimGoc(t);
        f = Xoay(f, nghieng, w, h);
        t = Lay(chuIn, w, h, f);
        double chu = CoChu(TimKhoi(t, null));
        // Chụp xa hoặc khổ giấy nhỏ: đưa chữ về cỡ bộ đọc quen
        if (chu > 0 && (chu < 22 || chu > 42))
        {
            double c = Math.Max(0.4, Math.Min(2.5, 30 / chu));
            c = Math.Min(c, Math.Sqrt(3e7 / (w * h)));
            f = Co(f, c); w *= c; h *= c;
            t = Lay(chuIn, w, h, f);
            chu = CoChu(TimKhoi(t, null));
        }
        if (chu > 0)
        {
            f = NanCong(f, t, chu);
            f = NanXien(f, Lay(chuIn, w, h, f), chu);
        }
        return new TrangPhang { Du = Lay(du, w, h, f), In = Lay(chuIn, w, h, f), Chu = chu };
    }

    // ---------- Đọc điểm ảnh ----------
    static Anh[] BaKenh(Bitmap b)
    {
        int k = Math.Max(1, b.Height / CAO);                                 // ảnh quá lớn thì gộp k x k điểm
        var a = Enumerable.Range(0, 3).Select(i => new Anh(b.Width / k, b.Height / k)).ToArray();
        // Vẽ lên nền trắng để PNG trong suốt không thành nền đen
        using (var v = new Bitmap(b.Width, b.Height, PixelFormat.Format24bppRgb))
        {
            using (var g = Graphics.FromImage(v)) { g.Clear(Color.White); g.DrawImage(b, 0, 0, b.Width, b.Height); }
            var d = v.LockBits(new Rectangle(0, 0, v.Width, v.Height), ImageLockMode.ReadOnly, v.PixelFormat);
            try
            {
                Parallel.For(0, a[0].H, y =>
                {
                    var hang = new byte[d.Stride]; var tong = new int[3 * a[0].W];
                    for (int j = 0; j < k; j++)
                    {
                        Marshal.Copy(d.Scan0 + (y * k + j) * d.Stride, hang, 0, hang.Length);
                        for (int x = 0; x < a[0].W * k; x++) for (int c = 0; c < 3; c++) tong[3 * (x / k) + c] += hang[3 * x + c];
                    }
                    for (int x = 0; x < a[0].W; x++) for (int c = 0; c < 3; c++) a[c].P[y * a[0].W + x] = (byte)(tong[3 * x + c] / (k * k));
                });
            }
            finally { v.UnlockBits(d); }
        }
        return a;                                                            // xanh dương, xanh lá, đỏ
    }

    static Anh Xam(Anh[] k)
    {
        var a = new Anh(k[0].W, k[0].H);
        for (int i = 0; i < a.P.Length; i++) a.P[i] = (byte)((k[0].P[i] * 29 + k[1].P[i] * 150 + k[2].P[i] * 77) >> 8);
        return a;
    }

    // Bút bi xanh, chữ ký, dấu đỏ không phải chữ in. Văn bản in toàn chữ màu thì giữ nguyên màu đó.
    static Anh BoMau(Anh[] k, Anh xam)
    {
        var loai = new byte[xam.P.Length]; var dem = new int[3];
        for (int i = 0; i < loai.Length; i++)
        {
            int x = k[0].P[i], l = k[1].P[i], d = k[2].P[i];
            if (x - d > 30 && d < 205) loai[i] = 1; else if (d - Math.Max(x, l) > 30 && l < 205) loai[i] = 2;
            if (xam.P[i] < 150) dem[loai[i]]++;
        }
        var kq = new Anh(xam.W, xam.H);
        int tong = dem.Sum();
        for (int i = 0; i < loai.Length; i++) kq.P[i] = loai[i] > 0 && dem[loai[i]] < 0.4 * tong ? (byte)255 : xam.P[i];
        return kq;
    }

    // Nền giấy là chỗ sáng nhất quanh mỗi điểm. Chia cho nền thì bóng tối và ánh vàng mất đi.
    static Anh BoBong(Anh a)
    {
        const int O = 8;
        int w = (a.W + O - 1) / O, h = (a.H + O - 1) / O;
        var n = Thu(a, O, w, h);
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

    // Bản in nhạt, scan xám: mực chỉ xám vừa thì nét mảnh bị coi là nền. Kéo cho mực về đen, cả ba kênh như nhau để giữ màu.
    static void LamDam(Anh[] k)
    {
        int muc = MucNhat(Xam(k));
        if (muc < 45) return;
        var b = Enumerable.Range(0, 256).Select(v => (byte)Math.Max(0, 255 - (255 - v) * 255.0 / (255 - muc))).ToArray();
        foreach (var a in k) for (int i = 0; i < a.P.Length; i++) a.P[i] = b[a.P[i]];
    }

    // Độ xám của một phần nghìn điểm tối nhất trang, 0 là đen hẳn. Đo theo cả trang: trang ít chữ mà đo theo phần
    // không trắng thì gặp hạt nhiễu, kéo đậm lên thành hàng nghìn đốm. Nhạt hơn 170 là nhiễu chứ không phải mực.
    static int MucNhat(Anh a)
    {
        var d = new int[256]; foreach (byte v in a.P) d[v]++;
        int t = 0, i = 0;
        while (i < 255 && (t += d[i]) < 0.001 * a.P.Length) i++;
        return i > 170 ? 0 : i;
    }

    static double[] Thu(Anh a, int o, int w, int h)
    {
        var tong = new double[w * h]; var dem = new int[w * h];
        for (int y = 0; y < a.H; y++) for (int x = 0; x < a.W; x++) { int i = Math.Min(h - 1, y / o) * w + Math.Min(w - 1, x / o); tong[i] += a.P[y * a.W + x]; dem[i]++; }
        for (int i = 0; i < tong.Length; i++) tong[i] /= Math.Max(1, dem[i]);
        return tong;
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

    // ---------- Tờ giấy trên mặt bàn ----------
    // Bốn góc theo thứ tự trên trái, trên phải, dưới phải, dưới trái. null là không thấy viền giấy rõ ràng.
    // ngoai: điểm nào khác 0 là mặt bàn, kể cả phần lọt vào giữa bốn góc vì mép giấy cong.
    static PointF[] TimGiay(Anh a, out Anh ngoai)
    {
        ngoai = null;
        int o = Math.Max(1, a.H / 400), w = a.W / o, h = a.H / o;
        var n = Quet(Quet(Thu(a, o, w, h), w, h, 3, true), w, h, 1, false);
        // Ngưỡng Otsu giữa giấy và mặt bàn
        var dem = new double[256];
        foreach (double v in n) dem[(int)v]++;
        double tong = 0, tat = n.Length, truoc = 0, tongTruoc = 0, tot = 0; int nguong = 0;
        for (int i = 0; i < 256; i++) tong += i * dem[i];
        for (int i = 0; i < 255; i++)
        {
            truoc += dem[i]; tongTruoc += i * dem[i];
            if (truoc == 0 || truoc == tat) continue;
            double m = tongTruoc / truoc - (tong - tongTruoc) / (tat - truoc), s = truoc * (tat - truoc) * m * m;
            if (s > tot) { tot = s; nguong = i; }
        }
        var tham = new bool[w * h]; var lon = new List<int>();
        for (int i = 0; i < n.Length; i++)
        {
            if (tham[i] || n[i] <= nguong) continue;
            var ds = new List<int> { i }; tham[i] = true;
            for (int j = 0; j < ds.Count; j++)
            {
                int x = ds[j] % w, y = ds[j] / w;
                if (x > 0) Them(ds, tham, n, nguong, ds[j] - 1);
                if (x < w - 1) Them(ds, tham, n, nguong, ds[j] + 1);
                if (y > 0) Them(ds, tham, n, nguong, ds[j] - w);
                if (y < h - 1) Them(ds, tham, n, nguong, ds[j] + w);
            }
            if (ds.Count > lon.Count) lon = ds;
        }
        if (lon.Count < 0.2 * n.Length || lon.Count > 0.96 * n.Length) return null;
        Func<Func<int, int>, PointF> goc = diem => { int i = lon.OrderByDescending(diem).First(); return new PointF((i % w + 0.5f) * o, (i / w + 0.5f) * o); };
        var g = new[] { goc(i => -(i % w) - i / w), goc(i => i % w - i / w), goc(i => i % w + i / w), goc(i => i / w - i % w) };
        // Loang từ mép ảnh vào, gặp giấy thì dừng, rồi lấn thêm một ô để bỏ cả viền mờ
        var ban = new bool[n.Length]; var laGiay = new bool[n.Length]; foreach (int i in lon) laGiay[i] = true;
        var hang = new List<int>();
        Action<int> vao = i => { if (!ban[i] && !laGiay[i]) { ban[i] = true; hang.Add(i); } };
        for (int x = 0; x < w; x++) { vao(x); vao((h - 1) * w + x); }
        for (int y = 0; y < h; y++) { vao(y * w); vao(y * w + w - 1); }
        for (int j = 0; j < hang.Count; j++) { int x = hang[j] % w, y = hang[j] / w; if (x > 0) vao(hang[j] - 1); if (x < w - 1) vao(hang[j] + 1); if (y > 0) vao(hang[j] - w); if (y < h - 1) vao(hang[j] + w); }
        // Phép lấy chỗ sáng nhất ở trên đã nới giấy ra 3 ô, nên lấn lại 5 ô
        var lan = Quet(ban.Select(v => v ? 1.0 : 0).ToArray(), w, h, 5, true);
        ngoai = new Anh(a.W, a.H);
        for (int y = 0; y < a.H; y++) for (int x = 0; x < a.W; x++) if (lan[Math.Min(h - 1, y / o) * w + Math.Min(w - 1, x / o)] > 0) ngoai.P[y * a.W + x] = 1;
        double dt = 0;
        for (int i = 0; i < 4; i++) { var p = g[i]; var q = g[(i + 1) % 4]; dt += (p.X * q.Y - q.X * p.Y) / 2.0; }
        return lon.Count * (double)o * o > 0.9 * dt && lon.Count * (double)o * o < 1.12 * dt ? g : null;
    }

    static void Them(List<int> ds, bool[] tham, double[] n, int nguong, int i) { if (!tham[i] && n[i] > nguong) { tham[i] = true; ds.Add(i); } }

    // Bóng đổ có thể cắt đôi tờ giấy: chỉ cắt theo viền khi gần như mọi dòng chữ nằm trong
    static bool ChuNamTrong(Anh a, PointF[] g)
    {
        var ds = TimKhoi(a, null); double chu = CoChu(ds);
        if (chu == 0) return false;
        int trong = 0, tat = 0;
        foreach (var d in Noi(ds, chu, 1.3, null).Where(d => d.Count >= 10))
            foreach (var k in d)
            {
                tat++;
                if (Enumerable.Range(0, 4).All(i => (g[(i + 1) % 4].X - g[i].X) * ((k.Y1 + k.Y2) / 2.0 - g[i].Y) - (g[(i + 1) % 4].Y - g[i].Y) * (k.Giua - g[i].X) >= 0)) trong++;
            }
        return tat > 0 && trong > 0.97 * tat;
    }

    static Phep PhoiCanh(PointF[] g, out double w, out double h)
    {
        Func<int, int, double> dai = (i, j) => Math.Sqrt(Math.Pow(g[i].X - g[j].X, 2) + Math.Pow(g[i].Y - g[j].Y, 2));
        w = Math.Max(dai(0, 1), dai(3, 2)); h = Math.Max(dai(0, 3), dai(1, 2));
        double[] X = { 0, w, w, 0 }, Y = { 0, 0, h, h };
        var a = new double[8, 8]; var b = new double[8];
        for (int i = 0; i < 4; i++)
        {
            double[] r1 = { X[i], Y[i], 1, 0, 0, 0, -X[i] * g[i].X, -Y[i] * g[i].X }, r2 = { 0, 0, 0, X[i], Y[i], 1, -X[i] * g[i].Y, -Y[i] * g[i].Y };
            for (int j = 0; j < 8; j++) { a[2 * i, j] = r1[j]; a[2 * i + 1, j] = r2[j]; }
            b[2 * i] = g[i].X; b[2 * i + 1] = g[i].Y;
        }
        var m = Giai(a, b);
        return (double x, double y, out double u, out double v) => { double z = m[6] * x + m[7] * y + 1; u = (m[0] * x + m[1] * y + m[2]) / z; v = (m[3] * x + m[4] * y + m[5]) / z; };
    }

    static double[] Giai(double[,] a, double[] b)
    {
        int n = b.Length;
        for (int i = 0; i < n; i++)
        {
            int p = i;
            for (int r = i + 1; r < n; r++) if (Math.Abs(a[r, i]) > Math.Abs(a[p, i])) p = r;
            if (Math.Abs(a[p, i]) < 1e-12) return new double[n];
            for (int c = 0; c < n; c++) { double t = a[i, c]; a[i, c] = a[p, c]; a[p, c] = t; }
            { double t = b[i]; b[i] = b[p]; b[p] = t; }
            for (int r = 0; r < n; r++)
            {
                if (r == i) continue;
                double q = a[r, i] / a[i, i];
                for (int c = i; c < n; c++) a[r, c] -= q * a[i, c];
                b[r] -= q * b[i];
            }
        }
        return Enumerable.Range(0, n).Select(i => b[i] / a[i, i]).ToArray();
    }

    // ---------- Các phép biến đổi, nối nhau rồi mới lấy điểm ảnh một lần ----------
    static Phep Co(Phep f, double c) { return (double x, double y, out double u, out double v) => f(x / c, y / c, out u, out v); }

    static Phep Xoay(Phep f, double goc, double w, double h)
    {
        double s = Math.Sin(goc * Math.PI / 180), c = Math.Cos(goc * Math.PI / 180);
        return (double x, double y, out double u, out double v) => { double p = x - w / 2, q = y - h / 2; f(p * c - q * s + w / 2, p * s + q * c + h / 2, out u, out v); };
    }

    static Anh Lay(Anh a, double w, double h, Phep f)
    {
        var kq = new Anh((int)w, (int)h);
        Parallel.For(0, kq.H, y =>
        {
            for (int x = 0; x < kq.W; x++)
            {
                double fx, fy; f(x, y, out fx, out fy);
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
        double tot = Enumerable.Range(-30, 61).AsParallel().Select(i => i * 0.5).Select(g => new { g, d = diem(g) }).OrderByDescending(v => v.d).First().g;
        return Enumerable.Range(-5, 11).Select(i => tot + i * 0.1).OrderByDescending(diem).First();
    }

    // ---------- Khối mực liền nhau ----------
    // nhan: số thứ tự khối của từng điểm, 0 là nền. Khối thứ i trong danh sách mang số i + 1.
    public static List<Khung> TimKhoi(Anh a, int[] nhan)
    {
        var cha = new List<int> { 0 }; var x1 = new List<int> { 0 }; var x2 = new List<int> { 0 }; var yy = new List<int> { 0 };
        Func<int, int> goc = i => { while (cha[i] != i) i = cha[i] = cha[cha[i]]; return i; };
        int truoc = 1, truocHet = 1;
        for (int y = 0; y < a.H; y++)
        {
            int dau = cha.Count, j = truoc, h = y * a.W;
            for (int x = 0; x < a.W; x++)
            {
                if (a.P[h + x] >= NGUONG) continue;
                int s = x;
                while (x < a.W && a.P[h + x] < NGUONG) x++;
                int id = cha.Count; cha.Add(id); x1.Add(s); x2.Add(x); yy.Add(y);
                while (j < truocHet && x2[j] < s) j++;
                for (int t = j; t < truocHet && x1[t] <= x; t++) { int p = goc(t), q = goc(id); if (p != q) cha[Math.Max(p, q)] = Math.Min(p, q); }
            }
            truoc = dau; truocHet = cha.Count;
        }
        var so = new int[cha.Count]; var kq = new List<Khung>();
        for (int i = 1; i < cha.Count; i++)
        {
            int g = goc(i);
            if (so[g] == 0) { kq.Add(new Khung { X1 = x1[i], X2 = x2[i], Y1 = yy[i], Y2 = yy[i] + 1 }); so[g] = kq.Count; }
            so[i] = so[g];
            var k = kq[so[g] - 1];
            k.X1 = Math.Min(k.X1, x1[i]); k.X2 = Math.Max(k.X2, x2[i]); k.Y2 = yy[i] + 1; k.Dem += x2[i] - x1[i];
            if (nhan != null) for (int x = x1[i]; x < x2[i]; x++) nhan[yy[i] * a.W + x] = so[i];
        }
        return kq;
    }

    // Chiều cao chữ thường gặp nhất, dấu thanh và vết bẩn không tính
    public static double CoChu(List<Khung> ds)
    {
        var h = ds.Where(k => k.Cao >= 8 && k.Cao <= 160 && k.Rong >= 4 && k.Rong < 8 * k.Cao && k.Dem >= 20).Select(k => k.Cao).OrderBy(v => v).ToList();
        if (h.Count < 20) return 0;
        int m = h[h.Count / 2];
        h = h.Where(v => v >= 0.6 * m).ToList();
        return h[h.Count / 2];
    }

    public static bool LaChu(Khung k, double chu) { return k.Cao >= 0.55 * chu && k.Cao <= 2.4 * chu && k.Rong <= 14 * chu; }

    // Nối chữ cạnh nhau thành dòng. vung: chỉ nối trong cùng một ô bảng.
    public static List<List<Khung>> Noi(List<Khung> tat, double chu, double cach, Func<Khung, int> vung)
    {
        var ds = tat.Where(k => LaChu(k, chu)).OrderBy(k => k.X1).ToList();
        var v = ds.Select(k => vung == null ? 0 : vung(k)).ToArray();
        var cha = Enumerable.Range(0, ds.Count).ToArray();
        Func<int, int> goc = i => { while (cha[i] != i) i = cha[i] = cha[cha[i]]; return i; };
        for (int i = 0; i < ds.Count; i++)
        {
            var a = ds[i]; int tot = -1; double ganNhat = double.MaxValue;
            for (int j = i + 1; j < ds.Count && ds[j].X1 - a.X2 <= cach * chu; j++)
            {
                var b = ds[j];
                if (v[i] != v[j] || Math.Min(a.Y2, b.Y2) - Math.Max(a.Y1, b.Y1) < 0.5 * Math.Min(a.Cao, b.Cao) || Math.Abs(a.Y2 - b.Y2) > 0.65 * chu) continue;
                double kc = Math.Max(0, b.X1 - a.X2) + 0.5 * Math.Abs(a.Y2 - b.Y2);
                if (kc < ganNhat) { ganNhat = kc; tot = j; }
            }
            if (tot >= 0) cha[goc(i)] = goc(tot);
        }
        return Enumerable.Range(0, ds.Count).GroupBy(goc).Select(g => g.Select(i => ds[i]).ToList()).ToList();
    }

    // ---------- Nắn cong ----------
    // Đường chân chữ của một dòng: đa thức theo x, bỏ dần điểm lệch như chân chữ g, y
    public static double[] ChanChu(List<Khung> d, double chu)
    {
        var p = d.Where(k => k.Cao >= 0.7 * chu).ToList();
        if (p.Count == 0) p = d;
        double x0 = d.Min(k => k.X1), r = Math.Max(1, d.Max(k => k.X2) - x0);
        // Chữ g, p, y kéo trung vị xuống nên bắt đầu từ mức hơi cao hơn
        var y = p.Select(k => (double)k.Y2).OrderBy(v => v).ToList();
        var he = new[] { y[(int)(y.Count * 0.4)], 0.0, 0 };
        for (int lan = 0; lan < 4; lan++)
        {
            int bac = r < 6 * chu || p.Count < 5 ? 1 : r < 25 * chu ? 2 : 3;
            double nguong = lan == 0 ? (bac == 1 ? 0.3 : 1.2) * chu : lan == 1 ? 0.35 * chu : 0.18 * chu;
            var dung = p.Where(k => Math.Abs(k.Y2 - Tri(he, x0, r, k.Giua)) < nguong).ToList();
            if (dung.Count < 3) break;
            var a = new double[bac, bac]; var b = new double[bac];
            foreach (var k in dung) { double t = (k.Giua - x0) / r; for (int i = 0; i < bac; i++) { b[i] += Math.Pow(t, i) * k.Y2; for (int j = 0; j < bac; j++) a[i, j] += Math.Pow(t, i + j); } }
            for (int i = 1; i < bac; i++) a[i, i] += 1e-3 * dung.Count;
            var m = Giai(a, b);
            he = new[] { m[0], bac > 1 ? m[1] : 0, bac > 2 ? m[2] : 0 };
        }
        return new[] { he[0], he[1], he[2], x0, r };
    }

    static double Tri(double[] h, double x0, double r, double x) { double t = (x - x0) / r; return h[0] + h[1] * t + h[2] * t * t; }
    public static double Tri(double[] h, double x) { return Tri(h, h[3], h[4], x); }

    // Mỗi dòng chữ in vốn thẳng. Tìm mặt cong trơn sao cho trừ đi thì mọi dòng dài đều nằm ngang.
    static Phep NanCong(Phep f, Anh t, double chu)
    {
        var dong = Noi(TimKhoi(t, null), chu, 1.6, null).Where(d => d.Count >= 8 && d.Max(k => k.X2) - d.Min(k => k.X1) > 0.12 * t.W).ToList();
        if (dong.Count < 3) return f;
        double yMin = dong.Min(d => d.Average(k => k.Y2)), yMax = dong.Max(d => d.Average(k => k.Y2)), xMin = dong.Min(d => d.Min(k => k.X1)), xMax = dong.Max(d => d.Max(k => k.X2));
        int bacY = dong.Count < 6 ? 0 : dong.Count < 12 ? 1 : 2, n = 5 * (bacY + 1);
        Func<double, double, double[]> co = (x, y) =>
        {
            x = 2 * (Math.Max(xMin, Math.Min(xMax, x)) - xMin) / (xMax - xMin) - 1; y = 2 * (Math.Max(yMin, Math.Min(yMax, y)) - yMin) / Math.Max(1, yMax - yMin) - 1;
            var r = new double[n]; double px = 1;
            for (int p = 0; p < 5; p++) { px *= x; double py = 1; for (int q = 0; q <= bacY; q++) { r[p * (bacY + 1) + q] = px * py; py *= y; } }
            return r;
        };
        // Bỏ chân chữ thấp hơn đường chung của dòng (g, p, y, dấu phẩy) trước khi khớp cả trang
        var diem = dong.Select(d => { var c = ChanChu(d, chu); return d.Where(k => k.Cao >= 0.7 * chu && Math.Abs(k.Y2 - Tri(c, k.Giua)) < 0.3 * chu).ToList(); }).Where(d => d.Count >= 6).ToList();
        if (diem.Count < 3) return f;
        var he = new double[n];
        for (int lan = 0; lan < 4; lan++)
        {
            var a = new double[n, n]; var b = new double[n]; int dem = 0;
            foreach (var d in diem)
            {
                double y = d.Average(k => k.Y2);
                var c = d.Select(k => co(k.Giua, y)).ToArray();
                var du = d.Select((k, i) => k.Y2 - Tich(c[i], he)).ToArray();
                double giua = du.OrderBy(v => v).ElementAt(du.Length / 2), nguong = (lan == 0 ? 99 : lan == 1 ? 0.6 : 0.25) * chu;
                var ok = Enumerable.Range(0, d.Count).Where(i => Math.Abs(du[i] - giua) < nguong).ToArray();
                if (ok.Length < 6) continue;
                var tb = Enumerable.Range(0, n).Select(j => ok.Average(i => c[i][j])).ToArray(); double yb = ok.Average(i => d[i].Y2);
                foreach (int i in ok) { dem++; for (int p = 0; p < n; p++) { double cp = c[i][p] - tb[p]; b[p] += cp * (d[i].Y2 - yb); for (int q = 0; q < n; q++) a[p, q] += cp * (c[i][q] - tb[q]); } }
            }
            for (int p = 0; p < n; p++) a[p, p] += 1e-4 * dem + 1e-9;
            he = Giai(a, b);
        }
        // Tính trước trên lưới 16 điểm cho nhanh, mặt cong rất trơn nên nội suy là đủ
        const int O = 16; int lw = t.W / O + 2, lh = t.H / O + 2; var luoi = new double[lw * lh];
        for (int y = 0; y < lh; y++) for (int x = 0; x < lw; x++) luoi[y * lw + x] = Tich(co(x * O, y * O), he);
        return (double x, double y, out double u, out double v) =>
        {
            int i = Math.Max(0, Math.Min(lw - 2, (int)(x / O))), j = Math.Max(0, Math.Min(lh - 2, (int)(y / O))); double p = x / O - i, q = y / O - j; int k = j * lw + i;
            f(x, y + (luoi[k] * (1 - p) + luoi[k + 1] * p) * (1 - q) + (luoi[k + lw] * (1 - p) + luoi[k + lw + 1] * p) * q, out u, out v);
        };
    }

    // Chụp chéo làm hai lề xiên đi. Tìm độ xiên mà nhiều đầu dòng thẳng hàng nhất, riêng cho lề trái và lề phải.
    static Phep NanXien(Phep f, Anh t, double chu)
    {
        double giua = t.H / 2.0;
        // Bảng có kẻ dọc thì đo thẳng trên nét kẻ: độ xiên = a + b * x
        var net = BoCuc.TimNet(t, null, false, 4 * chu, chu).Where(v => v.V > 0.03 * t.W && v.V < 0.97 * t.W).ToList();
        if (net.Count >= 3 && net.Max(v => v.V) - net.Min(v => v.V) > 0.3 * t.W)
        {
            var a = new double[2, 2]; var b = new double[2];
            foreach (var v in net) { double q = v.V / t.W, s = (v.VB - v.VA) / (v.B - v.A), n = v.B - v.A; a[0, 0] += n; a[0, 1] += n * q; a[1, 0] += n * q; a[1, 1] += n * q * q; b[0] += n * s; b[1] += n * s * q; }
            var m = Giai(a, b);
            if (Math.Abs(m[0]) < 0.2 && Math.Abs(m[0] + m[1]) < 0.2) return (double x, double y, out double u, out double v) => f(x + (y - giua) * (m[0] + m[1] * Math.Max(0, Math.Min(1, x / t.W))), y, out u, out v);
        }
        var dong = Noi(TimKhoi(t, null), chu, 1.6, null).Where(d => d.Count >= 6).ToList();
        if (dong.Count < 6) return f;
        Func<Func<List<Khung>, double>, double[]> tim = mep =>
        {
            var p = dong.Select(d => new { x = mep(d), y = d.Average(k => k.Y2) - giua }).ToList();
            double[] tot = null;
            for (double s = -0.16; s <= 0.1601; s += 0.004)
            {
                var x = p.Select(q => q.x - s * q.y).OrderBy(v => v).ToList();
                for (int i = 0, j = 0; i < x.Count; i++)
                {
                    while (x[i] - x[j] > 0.5 * chu) j++;
                    double diem = i - j + 1 - 3 * Math.Abs(s);
                    if (tot == null || diem > tot[0]) tot = new[] { diem, s, (x[i] + x[j]) / 2 };
                }
            }
            return tot[0] >= Math.Max(5, 0.25 * p.Count) ? tot : null;
        };
        var trai = tim(d => d.Min(k => k.X1)); var phai = tim(d => d.Max(k => k.X2));
        if (trai == null && phai == null) return f;
        if (trai == null) trai = phai; if (phai == null || phai[2] - trai[2] < 0.3 * t.W) phai = trai;
        double st = trai[1], sp = phai[1], xt = trai[2], xp = Math.Max(phai[2], xt + 1);
        return (double x, double y, out double u, out double v) => { double p = Math.Max(-0.3, Math.Min(1.3, (x - xt) / (xp - xt))); f(x + (y - giua) * (st + (sp - st) * p), y, out u, out v); };
    }

    static double Tich(double[] a, double[] b) { double t = 0; for (int i = 0; i < a.Length; i++) t += a[i] * b[i]; return t; }

    public static Anh ThuNho(Anh a, double k)
    {
        var r = new Anh(Math.Max(1, (int)(a.W * k)), Math.Max(1, (int)(a.H * k)));
        using (var b = RaBitmap(a)) using (var c = new Bitmap(r.W, r.H, PixelFormat.Format24bppRgb)) using (var g = Graphics.FromImage(c))
        {
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic; g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
            using (var t = new ImageAttributes()) { t.SetWrapMode(System.Drawing.Drawing2D.WrapMode.TileFlipXY); g.DrawImage(b, new Rectangle(0, 0, r.W, r.H), 0, 0, a.W, a.H, GraphicsUnit.Pixel, t); }
            var d = c.LockBits(new Rectangle(0, 0, r.W, r.H), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            var h = new byte[d.Stride];
            for (int y = 0; y < r.H; y++) { Marshal.Copy(d.Scan0 + y * d.Stride, h, 0, h.Length); for (int x = 0; x < r.W; x++) r.P[y * r.W + x] = h[3 * x]; }
            c.UnlockBits(d);
        }
        return r;
    }

    // Trừ đi bản làm mờ để nét chữ tách khỏi nền
    public static Anh LamNet(Anh a)
    {
        var m = a.P.Select(v => (double)v).ToArray(); var t = new double[m.Length];
        for (int lan = 0; lan < 3; lan++)
        {
            for (int q = 0; q < 2; q++)
            {
                int n = q == 0 ? a.H : a.W, dai = q == 0 ? a.W : a.H, b = q == 0 ? 1 : a.W, bn = q == 0 ? a.W : 1; const int R = 2;
                for (int i = 0; i < n; i++)
                {
                    double tong = 0; Func<int, double> lay = j => m[i * bn + Math.Max(0, Math.Min(dai - 1, j)) * b];
                    for (int j = -R; j <= R; j++) tong += lay(j);
                    for (int j = 0; j < dai; j++) { t[i * bn + j * b] = tong / (2 * R + 1); tong += lay(j + R + 1) - lay(j - R); }
                }
                var x = m; m = t; t = x;
            }
        }
        var r = new Anh(a.W, a.H);
        for (int i = 0; i < m.Length; i++) r.P[i] = (byte)Math.Max(0, Math.Min(255, 2 * a.P[i] - m[i]));
        return r;
    }

    public static Bitmap RaBitmap(Anh a)
    {
        var b = new Bitmap(a.W, a.H, PixelFormat.Format8bppIndexed);
        var bang = b.Palette;
        for (int i = 0; i < 256; i++) bang.Entries[i] = Color.FromArgb(i, i, i);
        b.Palette = bang;
        var d = b.LockBits(new Rectangle(0, 0, a.W, a.H), ImageLockMode.WriteOnly, b.PixelFormat);
        for (int y = 0; y < a.H; y++) Marshal.Copy(a.P, y * a.W, d.Scan0 + y * d.Stride, a.W);
        b.UnlockBits(d);
        return b;
    }
}
