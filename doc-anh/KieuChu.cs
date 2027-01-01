// Đo đậm, nghiêng, cỡ chữ ngay trên ảnh để bản Word giống bản giấy.
using System;
using System.Collections.Generic;
using System.Linq;

static class KieuChu
{
    static double TrungVi(IEnumerable<double> d) { var s = d.OrderBy(v => v).ToList(); return s.Count == 0 ? 0 : s[s.Count / 2]; }

    // Chân chữ thẳng hàng và cỡ đều nhau thì là chữ in
    public static bool DeuDong(Dong d)
    {
        var k = d.Khoi.Where(v => v.Cao >= 0.5 * d.Cao).ToList();
        if (k.Count < 4) return false;
        double cao = TrungVi(k.Select(v => (double)v.Cao)), chan = TrungVi(k.Select(v => (double)v.Y2));
        return k.Count(v => Math.Abs(v.Y2 - chan) < 0.2 * cao || Math.Abs(v.Y2 - chan - 0.33 * cao) < 0.15 * cao) >= 0.75 * k.Count && k.Count(v => v.Cao < 1.9 * cao && v.Rong < 4 * cao) >= 0.9 * k.Count;
    }

    public static void Do(Dong d)
    {
        var cao = d.Khoi.Select(k => (double)k.Cao).ToList();
        if (cao.Count > 0) { double m = TrungVi(cao); d.CaoChu = TrungVi(cao.Where(v => v >= 0.6 * m)); }
        foreach (var c in d.Ds)
        {
            var v = d.Dai.FirstOrDefault(x => c.X1 >= x.X0 - 4 && c.X2 <= x.X0 + x.A.W + 4);
            if (v == null) continue;
            var a = v.A; int x1 = Math.Max(0, c.X1 - v.X0), x2 = Math.Min(a.W, c.X2 - v.X0);
            // Dải cao 2,9 lần cỡ chữ, chân chữ ở 2,1 lần: lấy phần thân chữ thường
            double chu = (a.H - 24) / 2.9; int chan = (int)(2.1 * chu) + 12, tren = (int)(chan - 0.6 * chu), duoi = (int)(chan - 0.12 * chu);
            var net = new List<double>();
            for (int y = tren; y < duoi; y++)
                for (int x = x1; x < x2; x++)
                {
                    if (a.P[y * a.W + x] >= 200) continue;
                    double muc = 0; int s = x;
                    while (x < x2 && a.P[y * a.W + x] < 200) { muc += (255 - a.P[y * a.W + x]) / 255.0; x++; }
                    if (x - s < 0.75 * chu) net.Add(muc / chu);
                }
            double dung = Nhon(a, x1, x2, (int)(chan - chu), chan, 0);
            c.Net = net.Count < 6 ? 0 : TrungVi(net); c.Xien = dung == 0 ? 0 : Nhon(a, x1, x2, (int)(chan - chu), chan, 0.27) / dung;
        }
    }

    // Kéo xiên rồi cộng theo cột: chữ nghiêng mà kéo đúng góc thì các nét đứng dồn vào ít cột
    static double Nhon(Anh a, int x1, int x2, int y1, int y2, double xien)
    {
        int du = (int)(xien * (y2 - y1)) + 2; var cot = new double[x2 - x1 + 2 * du + 1];
        for (int y = Math.Max(0, y1); y < Math.Min(a.H, y2); y++) { int l = (int)Math.Round(xien * (y2 - y)); for (int x = x1; x < x2; x++) cot[x - x1 + du - l] += 255 - a.P[y * a.W + x]; }
        double t = cot.Sum(); return t == 0 ? 0 : cot.Sum(v => v * v) / t;
    }

    static int Dai(Chu c) { return c.S.Count(char.IsLetterOrDigit); }

    public static void Chot(List<Dong> dong)
    {
        var tat = dong.SelectMany(d => d.Ds).Where(c => c.Net > 0 && Dai(c) >= 2).ToList();
        if (tat.Count < 5) return;
        // Chữ thường là nhóm nét mảnh đông nhất: tìm chỗ tách rõ giữa nét mảnh và nét dày
        double mong = TrungVi(tat.SelectMany(s => Enumerable.Repeat(s.Net, Dai(s))).OrderBy(v => v).Take(Math.Max(1, tat.Sum(s => Dai(s)) * 6 / 10)));
        // Chữ đứng cho số đo quanh 0,8, chữ nghiêng quanh 1,07
        double dung = Math.Max(0.75, Math.Min(0.9, TrungVi(tat.Where(c => c.Xien > 0).Select(c => c.Xien))));
        foreach (var d in dong)
        {
            Danh(d, s => s.Net > 0 ? (s.Net / mong - 1.33) * 4 : 0, (c, v) => c.Dam = v);
            Danh(d, s => s.Xien > 0 ? (s.Xien - dung - 0.14) * 8 : 0, (c, v) => c.Nghieng = v);
        }
        // Cỡ chữ so với lời văn. Chữ hoa cao hơn chữ thường nên so riêng. Dòng ngắn hoặc nhiều số thì đo không chắc: theo dòng trên.
        Func<Dong, bool> hoa = d => { var l = d.ToString().Where(char.IsLetter).ToList(); return l.Count(char.IsUpper) > 0.7 * l.Count; };
        var van = dong.Where(d => !hoa(d) && d.CaoChu > 0 && d.Ds.Count > 5).ToList();
        if (van.Count < 3) return;
        double goc = TrungVi(van.Select(d => d.CaoChu)); Dong truoc = null;
        foreach (var d in dong)
        {
            string s = d.ToString(); double k = d.CaoChu / goc / (hoa(d) ? 1.3 : 1);
            if (s.Count(char.IsLetter) < 8 || s.Count(char.IsDigit) > 0.2 * s.Length) { if (truoc != null && d.X1 < truoc.X2 && d.X2 > truoc.X1 && d.Y1 - truoc.Y2 < 2 * d.Cao) d.Co = truoc.Co; }
            else if (k < 0.87 || k > 1.13) d.Co = (int)Math.Round(Math.Max(9, Math.Min(18, 14 * k)));
            truoc = d;
        }
    }

    // Cả dòng cùng kiểu thì theo cả dòng. Nửa dòng thì phải từ hai chữ liền nhau, để một chữ đo lệch không thành đậm.
    static void Danh(Dong d, Func<Chu, double> diem, Action<Chu, bool> dat)
    {
        var s = d.Ds.Select(c => Math.Max(-1, Math.Min(1, diem(c))) * Dai(c)).ToArray();
        double tong = s.Sum(v => Math.Abs(v)), duong = s.Where(v => v > 0).Sum();
        if (tong == 0 || d.Ds.Sum(c => Dai(c)) < 3) return;
        bool ca = duong > (d.Ds.Count <= 8 ? 0.65 : 0.8) * tong, khong = duong < 0.2 * tong;
        var kq = s.Select(v => ca || !khong && v > 0).ToArray();
        if (!ca && !khong)
        {
            for (int i = 0; i < kq.Length; i++) if (s[i] == 0 && i > 0) kq[i] = kq[i - 1];
            for (int i = 1; i + 1 < kq.Length; i++) if (kq[i - 1] == kq[i + 1]) kq[i] = kq[i - 1];
            for (int i = 0; i < kq.Length; ) { int j = i; while (j < kq.Length && kq[j] == kq[i]) j++; if (kq[i] && j - i < (i == 0 || j == kq.Length ? 2 : 3)) for (int q = i; q < j; q++) kq[q] = false; i = j; }
        }
        for (int i = 0; i < kq.Length; i++) dat(d.Ds[i], kq[i]);
    }
}
