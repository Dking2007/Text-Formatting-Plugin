// Từ trang phẳng ra bảng, cột, dòng. Tự chia dòng rồi đưa từng dòng cho bộ đọc, vì để bộ đọc tự chia thì nó trộn hai cột tiêu đề.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

class Chu { public string S; public double Diem; public int X1, X2; public double Net, Xien; public bool Dam, Nghieng, Khop, Xem; }      // Khop: các lần đọc đều ra một chữ

class Dai { public Anh A; public int X0, SoChu; public List<int[]> Tu; }      // Tu: x đầu, x cuối của từng chữ theo khe trắng

class Dong
{
    public List<Chu> Ds = new List<Chu>();
    public string Sua;                       // chữ người dùng đã sửa khi dò lại
    public Bitmap Anh;                       // ảnh gốc của dòng, để dò
    public string Nghi = "", May;            // May: chữ máy đoán ở chỗ viết tay, không ghi vào văn bản
    public string Cho = "";                  // vị trí trong bảng
    public int X1, X2, Y1, Y2;
    public List<int[]> Trong = new List<int[]>();    // chỗ chấm chấm hoặc mực bút: x đầu, x cuối, 1 là chấm chấm
    public List<Khung> Khoi;
    public List<Dai> Dai = new List<Dai>();  // các dải ảnh đưa vào bộ đọc, cắt ở chỗ trống rộng
    public int Vung;
    public int Co = 14;                      // cỡ chữ
    public double CaoChu; public int SoKhoi;
    public bool LaTrong;                     // chỉ có chấm chấm hoặc gạch để điền
    public double Chan { get { return Y2; } }
    public int Giua { get { return (X1 + X2) / 2; } }
    public int Cao { get { return Y2 - Y1; } }
    public override string ToString() { return Sua ?? string.Join(" ", Ds.Select(c => c.S)); }
}

class O { public int Hang, Cot, SoHang, SoCot; public List<Dong> Ds = new List<Dong>(); }

class Bang { public int[] X, Y; public List<O> O = new List<O>(); }

// Một phần của trang: các dòng thường, hoặc các cột cạnh nhau, hoặc bảng kẻ khung
class Phan { public List<Dong> Than; public List<List<Dong>> Cot; public Bang Bang; public int Y; }

class Trang
{
    public List<Phan> Phan; public int Rong; public double Chu;
    public IEnumerable<Dong> Ds { get { return Phan.SelectMany(p => p.Than ?? (p.Cot != null ? p.Cot.SelectMany(c => c) : p.Bang.O.SelectMany(o => o.Ds))); } }
}

// Nét kẻ từ A đến B, đầu ở VA, cuối ở VB
class Net { public int A, B; public double VA, VB; public double V { get { return (VA + VB) / 2; } } public double Tai(int i) { return VA + (VB - VA) * (i - A) / Math.Max(1, B - A); } }

static class BoCuc
{

    public static Trang Tach(TrangPhang t)
    {
        double chu = t.Chu; int w = t.In.W, h = t.In.H;
        var trang = new Trang { Phan = new List<Phan>(), Rong = w, Chu = chu };
        if (chu == 0) return trang;
        var sach = new Anh(w, h); Buffer.BlockCopy(t.In.P, 0, sach.P, 0, sach.P.Length);
        var ngang = TimNet(t.In, sach, true, 5 * chu, chu);
        var doc = TimNet(t.In, sach, false, 2.4 * chu, chu);
        var bang = TimBang(ngang, doc, chu);

        var nhan = new int[w * h];
        var khoi = Nan.TimKhoi(sach, nhan);
        Func<double, double, int> vung = (x, y) => VungCua(bang, x, y);
        // Mẩu nét kẻ còn sót sát đường kẻ của bảng thì bỏ
        Func<Khung, bool> vien = k => vung(k.Giua, (k.Y1 + k.Y2) / 2.0) > 0 && (
            k.Rong <= 0.35 * chu && doc.Any(n => k.Y2 > n.A && k.Y1 < n.B && Math.Abs(n.Tai((k.Y1 + k.Y2) / 2) - k.Giua) < 0.45 * chu)
            || k.Cao <= 0.35 * chu && ngang.Any(n => k.X2 > n.A && k.X1 < n.B && Math.Abs(n.Tai((int)k.Giua) - (k.Y1 + k.Y2) / 2.0) < 0.45 * chu));
        foreach (var k in khoi) if (vien(k)) k.Dem = 0;                      // Dem = 0 là khối đã bỏ
        var chamCham = TimCham(khoi, chu).Where(c => c.Count >= 5 || vung(c[0].Giua, c[0].Y1) == 0).ToList();
        var laCham = new HashSet<Khung>(chamCham.SelectMany(c => c));
        var dong = Nan.Noi(khoi.Where(k => k.Dem > 0 && !laCham.Contains(k)).ToList(), chu, 0.95, k => vung(k.Giua, (k.Y1 + k.Y2) / 2.0)).Select(d => TaoDong(d, vung)).ToList();
        // Dấu mũ, dấu hỏi chồng nhau đủ cao để bị tưởng là chữ: cụm nhỏ nằm ngay trên một dòng thì trả về cho dòng đó
        var lon = dong.Where(d => d.Khoi.Count >= 4).ToList();
        dong.RemoveAll(d => d.Khoi.Count <= 3 && d.Khoi.All(k => k.Cao <= 1.2 * chu) && lon.Any(l => l.Vung == d.Vung && d.X1 >= l.X1 - chu && d.X2 <= l.X2 + chu && Lech(l, d, chu) > 0.7 && Lech(l, d, chu) < 2.3));
        // Hàng chấm chấm cũng giữ chỗ trên dòng, để hai bên nó không bị tưởng là hai cột
        var netTrong = NetTrong(ngang, bang, khoi, chu); chamCham.AddRange(netTrong);
        foreach (var c in chamCham) { var d = TaoDong(c, vung); d.LaTrong = true; d.Trong.Add(new[] { d.X1, d.X2, 1 }); dong.Add(d); }

        // Trong một ô bảng, các cụm ngang nhau là một dòng
        var ketQua = new List<Dong>();
        foreach (var g in dong.Where(d => d.Vung > 0).GroupBy(d => d.Vung))
        {
            var ds = GopHang(g.ToList(), chu, vung);
            int so = g.Key / 10000 - 1; var b = bang[so]; var o = b.O[g.Key % 10000];
            foreach (var d in ds) d.Cho = "Bảng " + (so + 1) + ", hàng " + (o.Hang + 1) + ", cột " + (o.Cot + 1);
            o.Ds = ds; ketQua.AddRange(ds);
        }
        foreach (var b in bang) if (b.O.Any(o => o.Ds.Count > 0)) trang.Phan.Add(new Phan { Bang = b, Y = b.Y[0] });
        // Phần ngoài bảng: chia theo bảng để thứ tự trên dưới không lẫn
        var moc = trang.Phan.Select(p => p.Y).OrderBy(y => y).ToList();
        foreach (var g in dong.Where(d => d.Vung == 0).GroupBy(d => moc.Count(y => y < d.Y1)).OrderBy(g => g.Key).ToList())
            foreach (var p in ChiaCot(g.ToList(), chu, h, vung)) { trang.Phan.Add(p); ketQua.AddRange(p.Than ?? p.Cot.SelectMany(c => c)); }
        trang.Phan = trang.Phan.OrderBy(p => p.Y).ToList();
        // Gạch trang trí đứng một mình thì bỏ, chỉ giữ gạch nằm cùng hàng với chữ
        var laNet = new HashSet<Khung>(netTrong.SelectMany(c => c));
        Predicate<Dong> thua = d => d.Khoi.All(k => laNet.Contains(k));
        foreach (var p in trang.Phan) { if (p.Than != null) p.Than.RemoveAll(thua); else if (p.Cot != null) { foreach (var c in p.Cot) c.RemoveAll(thua); p.Cot.RemoveAll(c => c.Count == 0); } else foreach (var o in p.Bang.O) o.Ds.RemoveAll(thua); }
        ketQua.RemoveAll(thua);
        CatDai(t, sach, nhan, khoi, ketQua, chamCham, vung);
        return trang;
    }

    static double Lech(Dong l, Dong d, double chu) { return (l.Khoi.OrderBy(k => Math.Abs(k.Giua - d.Giua)).Take(5).Select(k => k.Y2).OrderBy(v => v).ElementAt(1) - (d.Y1 + d.Y2) / 2.0) / chu; }

    static Dong TaoDong(List<Khung> k, Func<double, double, int> vung)
    {
        var y = k.Select(v => v.Y2).OrderBy(v => v).ToList();
        return new Dong { Khoi = k, X1 = k.Min(v => v.X1), X2 = k.Max(v => v.X2), Y1 = k.Min(v => v.Y1), Y2 = y[(int)(y.Count * 0.4)], Vung = vung(k[0].Giua, (k[0].Y1 + k[0].Y2) / 2.0) };
    }

    // ---------- Đường kẻ ----------
    // Lần theo nét thẳng dài và mảnh, cho phép xiên và đứt vài điểm. sach khác null thì xóa nét khỏi đó.
    public static List<Net> TimNet(Anh a, Anh sach, bool ngang, double dai, double chu)
    {
        int n = ngang ? a.W : a.H, m = ngang ? a.H : a.W, bn = ngang ? 1 : a.W, bm = ngang ? a.W : 1;
        int day = (int)Math.Max(6, 0.4 * chu);
        // Mỗi j giữ đường dài nhất đang đi qua: độ dài, điểm đầu, số điểm đứt
        int[] d = new int[m], di = new int[m], dj = new int[m], hut = new int[m], d2 = new int[m], di2 = new int[m], dj2 = new int[m], hut2 = new int[m];
        var tho = new List<Net>();
        for (int i = 0; i <= n; i++)
        {
            Array.Clear(d2, 0, m);
            for (int j = 1; j < m - 1; j++)
            {
                bool den = i < n && a.P[j * bm + i * bn] < Nan.NGUONG;
                if (den)
                {
                    int t = d[j] > 0 ? j : -1;
                    if (d[j - 1] > (t < 0 ? 0 : d[t])) t = j - 1;
                    if (d[j + 1] > (t < 0 ? 0 : d[t])) t = j + 1;
                    if (t < 0) { d2[j] = 1; di2[j] = i; dj2[j] = j; } else { d2[j] = d[t] + 1; di2[j] = di[t]; dj2[j] = dj[t]; }
                    hut2[j] = 0;
                }
                else if (d[j] > 0)
                {
                    if (hut[j] < 3 && i < n) { d2[j] = d[j]; di2[j] = di[j]; dj2[j] = dj[j]; hut2[j] = hut[j] + 1; }
                    else if (d[j] >= dai) tho.Add(new Net { A = di[j], B = i - 1 - hut[j], VA = dj[j], VB = j });
                }
            }
            var x = d; d = d2; d2 = x; x = di; di = di2; di2 = x; x = dj; dj = dj2; dj2 = x; x = hut; hut = hut2; hut2 = x;
        }
        var kq = new List<Net>();
        foreach (var t in tho.Where(t => Math.Abs(t.VB - t.VA) <= 0.18 * (t.B - t.A)).OrderByDescending(t => t.B - t.A))
        {
            var c = kq.FirstOrDefault(k => t.A <= k.B + 1.5 * chu && t.B >= k.A - 1.5 * chu && Math.Abs(k.Tai((t.A + t.B) / 2) - t.V) <= 0.45 * chu);
            if (c != null && t.A >= c.A - 2 && t.B <= c.B + 2) continue;
            // Nét kẻ thì mảnh ở hầu hết chiều dài, còn chữ dính nhau thì không
            int manh = 0, tong = 0;
            for (int x = t.A; x <= t.B; x += 3) { tong++; int q = Dinh(a, x * bn, (int)t.Tai(x), bm, m); if (q >= 0 && DoDay(a, x * bn, q, bm, m, day) <= day) manh++; }
            if (manh < 0.65 * tong) continue;
            if (sach != null)
                for (int x = Math.Max(0, t.A - 3); x <= Math.Min(n - 1, t.B + 3); x++)
                {
                    int q = Dinh(a, x * bn, (int)t.Tai(x), bm, m);
                    if (q < 0 || DoDay(a, x * bn, q, bm, m, day) > day) continue;
                    for (int huong = -1; huong <= 1; huong += 2) for (int y = q; y >= 0 && y < m && a.P[y * bm + x * bn] < 235 && Math.Abs(y - q) <= day; y += huong) sach.P[y * bm + x * bn] = 255;
                }
            if (c == null) { kq.Add(t); continue; }
            if (t.A < c.A) { c.VA = t.VA; c.A = t.A; }
            if (t.B > c.B) { c.VB = t.VB; c.B = t.B; }
        }
        return kq;
    }

    // Điểm đen gần nhất quanh j, vì nét hơi cong nên không đúng từng điểm trên đường thẳng
    static int Dinh(Anh a, int i, int j, int bm, int m)
    {
        for (int k = 0; k <= 5; k++) { if (j + k < m && j + k >= 0 && a.P[(j + k) * bm + i] < Nan.NGUONG) return j + k; if (j - k >= 0 && j - k < m && a.P[(j - k) * bm + i] < Nan.NGUONG) return j - k; }
        return -1;
    }

    static int DoDay(Anh a, int i, int j, int bm, int m, int toiDa)
    {
        if (a.P[j * bm + i] >= Nan.NGUONG) return 0;
        int d = 1;
        for (int q = j - 1; q >= 0 && a.P[q * bm + i] < Nan.NGUONG && d <= toiDa; q--) d++;
        for (int q = j + 1; q < m && a.P[q * bm + i] < Nan.NGUONG && d <= toiDa; q++) d++;
        return d;
    }

    // ---------- Bảng ----------
    static List<Bang> TimBang(List<Net> ngang, List<Net> doc, double chu)
    {
        double s = 1.2 * chu;
        int n = ngang.Count; var cha = Enumerable.Range(0, n + doc.Count).ToArray();
        Func<int, int> goc = i => { while (cha[i] != i) i = cha[i] = cha[cha[i]]; return i; };
        for (int i = 0; i < n; i++) for (int j = 0; j < doc.Count; j++)
            if (doc[j].V > ngang[i].A - s && doc[j].V < ngang[i].B + s && ngang[i].V > doc[j].A - s && ngang[i].V < doc[j].B + s) cha[goc(i)] = goc(n + j);
        var kq = new List<Bang>();
        foreach (var g in Enumerable.Range(0, n + doc.Count).GroupBy(goc))
        {
            var hs = g.Where(i => i < n).Select(i => ngang[i]).ToList(); var vs = g.Where(i => i >= n).Select(i => doc[i - n]).ToList();
            var y = Cum(hs, 1.0 * chu); var x = Cum(vs, 1.0 * chu);
            // Mép bảng bị mất nét thì lấy theo đầu các nét còn lại
            if (hs.Count >= 2 && x.Count >= 1) { int a = TrungVi(hs.Select(v => v.A)), b = TrungVi(hs.Select(v => v.B)); if (x[0] - a > 2 * s) x.Insert(0, a); if (b - x[x.Count - 1] > 2 * s) x.Add(b); }
            if (vs.Count >= 2 && y.Count >= 1) { int a = TrungVi(vs.Select(v => v.A)), b = TrungVi(vs.Select(v => v.B)); if (y[0] - a > s) y.Insert(0, a); if (b - y[y.Count - 1] > s) y.Add(b); }
            int c = x.Count - 1, r = y.Count - 1;
            if (c < 1 || r < 1 || c * r < 2 || c > 30) continue;
            var bang = new Bang { X = x.ToArray(), Y = y.ToArray() };
            // Ô nào không có nét ngăn ở giữa thì gộp
            var o = Enumerable.Range(0, r * c).ToArray();
            Func<int, int> g2 = i => { while (o[i] != i) i = o[i] = o[o[i]]; return i; };
            for (int i = 0; i < r; i++) for (int j = 0; j < c; j++)
            {
                if (j + 1 < c && !CoNet(vs, x[j + 1], y[i], y[i + 1], chu)) o[g2(i * c + j + 1)] = g2(i * c + j);
                if (i + 1 < r && !CoNet(hs, y[i + 1], x[j], x[j + 1], chu)) o[g2((i + 1) * c + j)] = g2(i * c + j);
            }
            // Vùng gộp phải là hình chữ nhật, không thì tách lại từng ô
            foreach (var v in Enumerable.Range(0, r * c).GroupBy(g2))
            {
                int h1 = v.Min(i => i / c), h2 = v.Max(i => i / c), c1 = v.Min(i => i % c), c2 = v.Max(i => i % c);
                if (v.Count() == (h2 - h1 + 1) * (c2 - c1 + 1)) bang.O.Add(new O { Hang = h1, Cot = c1, SoHang = h2 - h1 + 1, SoCot = c2 - c1 + 1 });
                else foreach (int i in v) bang.O.Add(new O { Hang = i / c, Cot = i % c, SoHang = 1, SoCot = 1 });
            }
            if (bang.O.Count >= 2) kq.Add(bang);
        }
        return kq.OrderBy(b => b.Y[0]).ToList();
    }

    static int TrungVi(IEnumerable<int> d) { var s = d.OrderBy(v => v).ToList(); return s[s.Count / 2]; }

    static List<int> Cum(List<Net> d, double gan)
    {
        var kq = new List<List<Net>>();
        foreach (var n in d.OrderBy(n => n.V)) if (kq.Count > 0 && n.V - kq[kq.Count - 1].Last().V < gan) kq[kq.Count - 1].Add(n); else kq.Add(new List<Net> { n });
        return kq.Select(c => (int)(c.Sum(n => n.V * (n.B - n.A)) / c.Sum(n => n.B - n.A))).ToList();
    }

    static bool CoNet(List<Net> ds, double v, int a, int b, double chu)
    {
        return ds.Where(n => Math.Abs(n.Tai((a + b) / 2) - v) < chu).Sum(n => Math.Max(0, Math.Min(b, n.B) - Math.Max(a, n.A))) > 0.5 * (b - a);
    }

    static int VungCua(List<Bang> bang, double x, double y)
    {
        for (int b = 0; b < bang.Count; b++)
        {
            var g = bang[b];
            if (x < g.X[0] || x > g.X[g.X.Length - 1] || y < g.Y[0] || y > g.Y[g.Y.Length - 1]) continue;
            int o = g.O.FindIndex(c => x >= g.X[c.Cot] && x <= g.X[c.Cot + c.SoCot] && y >= g.Y[c.Hang] && y <= g.Y[c.Hang + c.SoHang]);
            if (o >= 0) return (b + 1) * 10000 + o;
        }
        return 0;
    }

    // ---------- Chỗ chấm chấm để điền tay ----------
    static List<List<Khung>> TimCham(List<Khung> khoi, double chu)
    {
        var nho = khoi.Where(k => k.Cao <= 0.3 * chu && k.Dem >= 3).OrderBy(k => k.X1).ToList();
        var kq = new List<List<Khung>>(); var dung = new HashSet<Khung>();
        for (int i = 0; i < nho.Count; i++)
        {
            if (dung.Contains(nho[i])) continue;
            var d = new List<Khung> { nho[i] };
            for (int j = i + 1; j < nho.Count && nho[j].X1 - d[d.Count - 1].X2 < 0.9 * chu; j++)
                if (!dung.Contains(nho[j]) && Math.Abs(nho[j].Y2 - d[d.Count - 1].Y2) <= 0.16 * chu) d.Add(nho[j]);
            if (d.Sum(k => Math.Max(1, k.Rong / (0.35 * chu))) < 5 || d[d.Count - 1].X2 - d[0].X1 < 1.5 * chu) continue;     // chấm in mờ hay dính thành vạch
            // Vài mẩu dài ngắn không đều, ngay trên là nét chữ: chân các chữ số in đứt nét, hoặc gạch chân bị đứt. Hàng chấm thì nhiều mẩu nhỏ đều nhau.
            if (d.Count < 8 && d.Max(k => k.Rong) >= 0.5 * chu)
            {
                int a = d[0].X1, b = d[d.Count - 1].X2, y = d.Min(k => k.Y1);
                if (khoi.Where(k => k.Cao > 0.3 * chu && k.Y2 > y - 0.8 * chu && k.Y1 < y).Sum(k => Math.Max(0, Math.Min(b, k.X2) - Math.Max(a, k.X1))) > 0.5 * (b - a)) continue;
            }
            kq.Add(d); foreach (var k in d) dung.Add(k);
        }
        return kq;
    }

    // Gạch dài không có chữ in phía trên cũng là chỗ để điền
    static List<List<Khung>> NetTrong(List<Net> ngang, List<Bang> bang, List<Khung> khoi, double chu)
    {
        return ngang.Where(n => VungCua(bang, (n.A + n.B) / 2.0, n.V) == 0 && !bang.Any(b => n.V > b.Y[0] - chu && n.V < b.Y[b.Y.Length - 1] + chu)
                && khoi.Where(k => Nan.LaChu(k, chu) && k.Y2 > n.V - 1.8 * chu && k.Y2 < n.V + 0.4 * chu).Sum(k => Math.Max(0, Math.Min(n.B, k.X2) - Math.Max(n.A, k.X1))) < 0.15 * (n.B - n.A))
            .Select(n => new List<Khung> { new Khung { X1 = n.A, X2 = n.B, Y1 = (int)n.V - 2, Y2 = (int)n.V + 2 } }).ToList();
    }

    // ---------- Cột ----------
    static List<List<Dong>> ThanhHang(List<Dong> ds, double chu)
    {
        var kq = new List<List<Dong>>();
        foreach (var d in ds.OrderBy(d => d.Chan))
        {
            var h = kq.LastOrDefault();
            // Hai cụm chồng nhau theo chiều ngang thì không thể cùng một dòng
            if (h != null && d.Chan - h.Average(v => v.Chan) < 0.6 * chu && !h.Any(v => !v.LaTrong && !d.LaTrong && Math.Min(v.X2, d.X2) - Math.Max(v.X1, d.X1) > 0.5 * chu)) h.Add(d); else kq.Add(new List<Dong> { d });
        }
        return kq;
    }

    static List<Dong> GopHang(List<Dong> ds, double chu, Func<double, double, int> vung) { return ThanhHang(ds, chu).Select(h => GopDong(h, vung)).ToList(); }

    static Dong GopDong(List<Dong> h, Func<double, double, int> vung) 
    {
        if (h.Count == 1) return h[0];
        var g = TaoDong(h.SelectMany(d => d.Khoi).ToList(), vung);
        g.Trong = h.SelectMany(d => d.Trong).ToList();
        return g;
    }

    // Các khe trắng chạy suốt những hàng này
    static List<int[]> Khe(IEnumerable<Dong> ds, double rong)
    {
        var kq = new List<int[]>(); int het = int.MaxValue;
        foreach (var d in ds.OrderBy(d => d.X1)) { if (het != int.MaxValue && d.X1 - het >= rong) kq.Add(new[] { het, d.X1 }); het = het == int.MaxValue ? d.X2 : Math.Max(het, d.X2); }
        return kq;
    }

    // Chỉ hai khối có cột: khối tiêu đề và khối ký. Dấu hiệu chắc chắn là có dòng hai bên đứng ngang nhau, khe trắng một mình thì chưa đủ.
    static List<Phan> ChiaCot(List<Dong> ds, double chu, int cao, Func<double, double, int> vung)
    {
        var kq = new List<Phan>();
        if (ds.Count == 0) return kq;
        ds = NoiKhe(ds, chu, vung).OrderBy(d => d.Y1 + d.Y2).ToList();
        double le = ds.Min(d => d.X1), rong = ds.Max(d => d.X2) - le;
        var lam = new Stack<List<Dong>>(); lam.Push(ds);
        while (lam.Count > 0)
        {
            var g = lam.Pop(); double khe;
            var k = KhoiCot(g, chu, cao, le, rong, out khe);
            if (k == null) { kq.Add(new Phan { Than = GopHang(g, chu, vung), Y = g.Min(d => d.Y1) }); continue; }
            // Khối ký có khi ba cột: cột thêm phải có dòng chữ thật, không phải một mẩu lẻ
            var hang = ThanhHang(k, chu); var ngang = hang.SelectMany(h => Khe(h.Where(d => !Vun(d)), 2.2 * chu)).ToList();
            var ranh = new List<double> { khe };
            foreach (var v in Khe(k.Where(d => !Vun(d)), 1.2 * chu).Where(v => ngang.Any(n => n[0] <= v[0] && n[1] >= v[1])).Select(v => (v[0] + v[1]) / 2.0))
            {
                if (ranh.Any(r => !k.Any(d => !Vun(d) && d.Giua > Math.Min(r, v) && d.Giua < Math.Max(r, v)))) continue;
                ranh.Add(v);
            }
            ranh.Sort();
            kq.Add(new Phan { Cot = k.GroupBy(d => ranh.Count(v => v < d.Giua)).OrderBy(c => c.Key).Select(c => GopHang(c.ToList(), chu, vung)).ToList(), Y = k.Min(d => d.Y1) });
            var trong = new HashSet<Dong>(k); int giua = k.Min(d => d.Y1 + d.Y2);
            var tren = g.Where(d => !trong.Contains(d) && d.Y1 + d.Y2 < giua).ToList(); var duoi = g.Where(d => !trong.Contains(d) && d.Y1 + d.Y2 >= giua).ToList();
            if (tren.Count > 0) lam.Push(tren);
            if (duoi.Count > 0) lam.Push(duoi);
        }
        return kq;
    }

    static bool Vun(Dong d) { return !d.LaTrong && d.Khoi.Count <= 2; }

    // Hai dòng chữ đứng ngang nhau, khe giữa đủ rộng
    static bool NgangNhau(Dong a, Dong b, double chu)
    {
        return b.X1 - a.X2 >= 1.2 * chu && !Vun(a) && !Vun(b) && !a.LaTrong && !b.LaTrong && Math.Min(a.Y2, b.Y2) - Math.Max(a.Y1, b.Y1) > 0.35 * Math.Min(a.Cao, b.Cao);
    }

    // Các cặp đứng ngang nhau mà giữa hai bên không còn mẩu chữ nào
    static List<Dong[]> TimCap(List<Dong> ds, double chu)
    {
        return ds.SelectMany(a => ds.Where(b => NgangNhau(a, b, chu) && !ds.Any(c => c != a && c != b && c.X2 > a.X2 && c.X1 < b.X1 && Math.Min(a.Y2, c.Y2) - Math.Max(a.Y1, c.Y1) > 0.35 * Math.Min(a.Cao, c.Cao) && !c.LaTrong)).Select(b => new[] { a, b })).ToList();
    }

    // Dòng căn đều hai bên hay có khe rộng. Khe hẹp mà dòng trên, dòng dưới không có khe cùng chỗ thì vẫn là một dòng.
    static List<Dong> NoiKhe(List<Dong> ds, double chu, Func<double, double, int> vung)
    {
        var cap = TimCap(ds, chu);
        var kq = new List<Dong>();
        foreach (var h in ThanhHang(ds, chu))
        {
            List<Dong> cum = null;
            foreach (var d in h.OrderBy(d => d.X1))
            {
                Dong t = cum == null ? null : cum[cum.Count - 1];
                double g = t == null ? 0 : (t.X2 + d.X1) / 2.0;
                bool noi = t != null && d.X1 - t.X2 < 3 * chu && !cap.Any(c => c[0] != t && c[1] != d && c[1].X1 - c[0].X2 > 2.5 * chu && c[0].X2 < g && c[1].X1 > g && Math.Abs(c[1].Giua - d.Giua) < 4 * chu && Math.Abs(c[0].Y2 - t.Y2) > 0.6 * chu && Math.Abs(c[0].Y2 - t.Y2) < 3 * chu);
                if (noi) cum.Add(d); else { if (cum != null) kq.Add(GopDong(cum, vung)); cum = new List<Dong> { d }; }
            }
            kq.Add(GopDong(cum, vung));
        }
        return kq;
    }

    // Khối hai cột lớn nhất trong nhóm dòng này, null là không có. khe: chỗ chia cột.
    static List<Dong> KhoiCot(List<Dong> ds, double chu, int cao, double le, double rong, out double khe)
    {
        khe = 0; List<Dong> tot = null; double diemTot = 0;
        var thu = new List<double>();
        var cap = TimCap(ds, chu);
        foreach (var c in cap) if (c[1].X1 > le + 0.2 * rong && c[0].X2 < le + 0.8 * rong) for (int i = 1; i < 4; i++) thu.Add(c[0].X2 + (c[1].X1 - c[0].X2) * i / 4.0);
        foreach (double x in thu.Select(v => Math.Round(v / (0.5 * chu)) * 0.5 * chu).Distinct())
        {
            var doan = new List<Dong>();
            for (int i = 0; i <= ds.Count; i++)
            {
                if (i < ds.Count && (Vun(ds[i]) || ds[i].X1 >= x || ds[i].X2 <= x)) { doan.Add(ds[i]); continue; }
                double rongKhe; var k = GotKhoi(doan, cap, x, chu, cao, le, rong, out rongKhe);
                if (k != null)
                {
                    double diem = k.Count(d => !Vun(d)) + 2 * cap.Count(c => c[0].X2 <= x && c[1].X1 >= x && k.Contains(c[0]) && k.Contains(c[1])) + Math.Min(0.9, rongKhe / (20 * chu));
                    if (diem > diemTot) { diemTot = diem; tot = k; khe = x; }
                }
                doan = new List<Dong>();
            }
        }
        return tot;
    }

    // Bỏ ở hai đầu những dòng của phần khác: chỉ giữ dòng thẳng với cột và ở gần
    static List<Dong> GotKhoi(List<Dong> ds, List<Dong[]> tatCap, double x, double chu, int cao, double le, double rong, out double rongKhe)
    {
        rongKhe = 0;
        var co = new HashSet<Dong>(ds); var cap = tatCap.Where(c => c[0].X2 <= x && c[1].X1 >= x && co.Contains(c[0]) && co.Contains(c[1])).ToList();
        // Cặp khe hẹp chỉ tính khi cả hai bên thẳng giữa với cặp khe rộng, không thì là dòng lời văn nằm sát khối
        var chac = cap.Where(c => c[1].X1 - c[0].X2 >= 3 * chu).ToList();
        if (chac.Count > 0) cap = cap.Where(c => chac.Contains(c) || chac.Any(v => Math.Abs(v[0].Giua - c[0].Giua) < 0.05 * rong && Math.Abs(v[1].Giua - c[1].Giua) < 0.05 * rong)).ToList();
        else if (cap.Count < 2) return null;
        if (cap.Count == 0 || cap.Count(c => c[0].X1 - le < 0.04 * rong && le + rong - c[1].X2 < 0.04 * rong) * 2 > cap.Count) return null;      // lời văn căn đều
        var ngang = cap.SelectMany(c => c).Distinct().ToList();
        int y1 = ngang.Min(d => d.Y1), y2 = ngang.Max(d => d.Y2); bool dau = y1 < 0.35 * cao;
        var giu = ds.Where(d => d.Y1 >= y1 && d.Y2 <= y2).ToList();
        foreach (var d in ds.Where(d => !giu.Contains(d)).Where(d => d.Y1 < y1).OrderByDescending(d => d.Y2).ToList())
        {
            var cot = giu.Where(v => !Vun(v) && v.Giua < x == d.Giua < x).ToList();
            if (!Vun(d) && (y1 - d.Y2 > 1.9 * chu || !ThangCot(cot, new List<Dong> { d }, chu, rong, false))) break;
            giu.Add(d); y1 = Math.Min(y1, d.Y1);
        }
        foreach (var d in ds.Where(d => !giu.Contains(d)).Where(d => d.Y2 > y2).OrderBy(d => d.Y2).ToList())
        {
            var cot = giu.Where(v => !Vun(v) && !v.LaTrong && v.Giua < x == d.Giua < x).ToList();
            if (!Vun(d) && !d.LaTrong)
            {
                if (d.Y1 - y2 > (dau ? 3.3 : 18) * chu) break;
                if (!ThangCot(cot, new List<Dong> { d }, chu, rong, d.Giua < x || d.Y1 - y2 < 1.5 * chu))
                {
                    if (dau || d.Khoi.Count >= 12 || d.X2 - d.X1 > 0.5 * rong) break;
                    continue;                                                // mẩu chữ ký, hoa văn dấu nằm giữa chức vụ và họ tên
                }
            }
            giu.Add(d); if (!Vun(d)) y2 = Math.Max(y2, d.Y2);
        }
        var t = giu.Where(d => d.X2 <= x && !Vun(d)).ToList(); var p = giu.Where(d => d.X1 >= x && !Vun(d)).ToList();
        if (t.Count + p.Count < 3) return null;
        rongKhe = p.Min(d => d.X1) - t.Max(d => d.X2);
        return rongKhe < 1.2 * chu ? null : giu;
    }

    // Cột phải chỉ so điểm giữa, vì tên loại ở giữa trang có thể gần thẳng mép trái với Quốc hiệu
    static bool ThangCot(List<Dong> cot, List<Dong> ds, double chu, double rong, bool canMep = true)
    {
        double g = (ds.Min(d => d.X1) + ds.Max(d => d.X2)) / 2.0, x = ds.Min(d => d.X1);
        return ThanhHang(cot, chu).Any(h => Math.Abs((h.Min(d => d.X1) + h.Max(d => d.X2)) / 2.0 - g) < 0.05 * rong || (canMep && Math.Abs(h.Min(d => d.X1) - x) < 0.02 * rong));
    }

    // ---------- Dải ảnh của từng dòng ----------
    static void CatDai(TrangPhang t, Anh sach, int[] nhan, List<Khung> khoi, List<Dong> dong, List<List<Khung>> cham, Func<double, double, int> vung)
    {
        double chu = t.Chu; int w = sach.W, h = sach.H;
        // 0 là vết bẩn, -1 là khối dính hai dòng nên dòng nào cũng vẽ, còn lại là số thứ tự dòng
        var chuCua = new int[khoi.Count + 1]; var laCham = new HashSet<Khung>(cham.SelectMany(c => c));
        var chan = dong.Select(d => Nan.ChanChu(d.Khoi, chu)).ToList();
        var so = new Dictionary<Khung, int>();
        for (int i = 0; i < khoi.Count; i++) so[khoi[i]] = i + 1;
        for (int i = 0; i < dong.Count; i++) foreach (var k in dong[i].Khoi) if (!laCham.Contains(k)) chuCua[so[k]] = i + 1;
        Func<Khung, int> gan = k =>
        {
            int tot = 0; double kc = 9; int v = vung(k.Giua, (k.Y1 + k.Y2) / 2.0);
            for (int i = 0; i < dong.Count; i++)
            {
                var d = dong[i];
                if (d.Vung != v || k.Giua < d.X1 - 1.2 * chu || k.Giua > d.X2 + 1.2 * chu) continue;
                double c = (Nan.Tri(chan[i], k.Giua) - (k.Y1 + k.Y2) / 2.0) / chu;
                if (c < -0.7 || c > 2.3) continue;
                c = c < 0 ? -c : c > 1 ? c - 1 : 0;
                if (c < kc) { kc = c; tot = i + 1; }
            }
            return tot;
        };
        for (int i = 0; i < khoi.Count; i++)
        {
            var k = khoi[i];
            if (chuCua[i + 1] != 0 || laCham.Contains(k) || k.Dem < 5) continue;
            if (k.Cao <= 1.2 * chu && k.Rong < 4 * chu)
            {
                int g = gan(k);
                // Chấm lẻ sát chỗ điền là đuôi của hàng chấm chấm
                if (g > 0 && k.Cao <= 0.3 * chu && dong[g - 1].Trong.Any(v => v[2] == 1 && k.X2 > v[0] - chu && k.X1 < v[1] + chu) && Math.Abs(Nan.Tri(chan[g - 1], k.Giua) - k.Y2) < 0.25 * chu) g = 0;
                chuCua[i + 1] = g;
            }
            else if (k.Cao < 4.5 * chu && k.Cao > 2.2 * chu && k.Rong < 14 * chu) chuCua[i + 1] = -1;
        }
        for (int i = 0; i < dong.Count; i++)
        {
            var d = dong[i]; int tren = (int)(2.1 * chu), cao = (int)(2.9 * chu);
            const int LE = 12;
            var that = d.Khoi.Where(k => !laCham.Contains(k)).OrderBy(k => k.X1).ToList();
            for (int q = 0; q < that.Count; )
            {
                int x1 = that[q].X1, x2 = that[q].X2, so1 = 0;
                for (; q < that.Count && that[q].X1 - x2 < 2.2 * chu; q++) { x2 = Math.Max(x2, that[q].X2); so1++; }
                x1 = Math.Max(0, x1 - (int)(0.8 * chu)); x2 = Math.Min(w, x2 + (int)(0.8 * chu));
                var a = new Anh(x2 - x1 + 2 * LE, cao + 2 * LE);
                for (int p = 0; p < a.P.Length; p++) a.P[p] = 255;
                for (int x = x1; x < x2; x++)
                {
                    int y0 = (int)Math.Round(Nan.Tri(chan[i], x)) - tren;
                    for (int y = Math.Max(0, 2 - y0); y < cao && y0 + y < h - 2; y++)
                    {
                        int v = (y0 + y) * w + x, c = nhan[v];
                        // Viền mờ của chữ thì giữ, vệt mờ đứng một mình thì bỏ
                        if (c == 0 && sach.P[v] < 250 && x > 1 && x < w - 2) foreach (int l in new[] { 1, -1, w, -w, 2, -2, 2 * w, -2 * w }) if (nhan[v + l] != 0) { c = nhan[v + l]; if (chuCua[c] == i + 1) break; }
                        if (c != 0 && (chuCua[c] == i + 1 || chuCua[c] == -1)) a.P[(y + LE) * a.W + x - x1 + LE] = sach.P[v];
                    }
                }
                var tu = new List<int[]>();
                foreach (var k in that.Skip(q - so1).Take(so1)) if (tu.Count > 0 && k.X1 - tu[tu.Count - 1][1] < 0.22 * chu) tu[tu.Count - 1][1] = Math.Max(tu[tu.Count - 1][1], k.X2); else tu.Add(new[] { k.X1, k.X2 });
                d.Dai.Add(new Dai { A = a, X0 = x1 - LE, SoChu = so1, Tu = tu });
            }
            // Mực bút nằm trên dòng
            int muc = -1, cuoi = -1, trongDong = 0, tatCa = 0;
            int xa = Math.Max(0, d.X1 - (int)(6 * chu)), xb = Math.Min(w, d.X2 + (int)(10 * chu));
            for (int x = xa; x <= xb; x++)
            {
                int dem = 0;
                if (x < xb && vung(x, d.Y2 - chu / 2) == d.Vung)
                    for (int y = Math.Max(0, (int)(Nan.Tri(chan[i], Math.Max(d.X1, Math.Min(d.X2, x))) - 1.4 * chu)); y < Math.Min(h, Nan.Tri(chan[i], Math.Max(d.X1, Math.Min(d.X2, x))) + 0.3 * chu); y++) if (t.Du.P[y * w + x] < 150 && t.In.P[y * w + x] > 200) dem++;
                if (x < xb && dem > 0)
                {
                    // Chữ ký vươn lên xuống khỏi dòng, chữ điền tay thì nằm gọn trong dòng
                    trongDong += dem;
                    for (int y = Math.Max(0, d.Y2 - (int)(3.2 * chu)); y < Math.Min(h, d.Y2 + 2 * chu); y++) if (t.Du.P[y * w + x] < 150 && t.In.P[y * w + x] > 200) tatCa++;
                }
                if (dem >= 2) { if (muc < 0) { muc = x; trongDong = tatCa = 0; } cuoi = x; }
                else if (muc >= 0 && (x - cuoi > 1.5 * chu || x == xb)) { if (cuoi - muc > 0.6 * chu && trongDong >= 0.7 * tatCa) d.Trong.Add(new[] { muc, cuoi, 0 }); muc = -1; }
            }
            CatAnh(t.Du, d, chu);
        }
    }

    static void CatAnh(Anh a, Dong d, double chu)
    {
        int x1 = d.X1, x2 = d.X2; foreach (var v in d.Trong) { x1 = Math.Min(x1, v[0]); x2 = Math.Max(x2, v[1]); }
        // Cắt đuôi chấm chấm không có nét bút, để ảnh chữ hiện to
        if (d.Trong.Any(v => v[2] == 1 && v[1] >= x2 - 2 * chu))
        {
            int het = x2;
            Func<int, bool> coMuc = x => { int n = 0; for (int y = Math.Max(0, (int)(d.Y2 - 1.5 * chu)); y < Math.Min(a.H, d.Y2 - 0.35 * chu); y++) if (a.P[y * a.W + x] < 150) n++; return n >= 2; };
            while (het > x1 && !(het < a.W && coMuc(het))) het--;
            x2 = Math.Min(x2, Math.Max(het, x1) + (int)(6 * chu));
        }
        var o = Rectangle.Intersect(new Rectangle(0, 0, a.W, a.H), Rectangle.FromLTRB(x1 - 20, (int)(d.Y2 - 2 * chu), x2 + 20, (int)(d.Y2 + 0.9 * chu)));
        var c = new Anh(o.Width / 2, o.Height / 2);
        for (int y = 0; y < c.H; y++) for (int x = 0; x < c.W; x++) { int i = (o.Y + 2 * y) * a.W + o.X + 2 * x; c.P[y * c.W + x] = (byte)((a.P[i] + a.P[i + 1] + a.P[i + a.W] + a.P[i + a.W + 1]) / 4); }
        d.Anh = Nan.RaBitmap(c);
    }
}
