// Khung "Ảnh thành văn bản" gắn bên phải cửa sổ Word. Nút trên tab Thể thức gọi Mo().
// Word nạp file này như một add-in COM, chỉ khi người dùng bấm nút.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("ND30 - Ảnh thành văn bản")]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]
[assembly: ComVisible(false)]

// Ba giao diện chuẩn của Office, khai lại ở đây để không phải kèm thư viện của Microsoft
[ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
interface IDTExtensibility2
{
    [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app, int cach, [MarshalAs(UnmanagedType.IDispatch)] object addin, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array them);
    [DispId(2)] void OnDisconnection(int cach, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array them);
    [DispId(3)] void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array them);
    [DispId(4)] void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array them);
    [DispId(5)] void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array them);
}

[ComImport, Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
interface ICustomTaskPaneConsumer { [DispId(1)] void CTPFactoryAvailable([MarshalAs(UnmanagedType.IDispatch)] object xuong); }

[ComVisible(true), Guid("6D8F3C52-0E0B-4C56-9A53-2D1F7C3B3001"), ProgId("ND30.DocAnh"), ClassInterface(ClassInterfaceType.AutoDispatch)]
public class NoiVoiWord : IDTExtensibility2, ICustomTaskPaneConsumer
{
    internal static dynamic Word;
    dynamic xuong;
    readonly List<object> khung = new List<object>();

    void IDTExtensibility2.OnConnection(object app, int cach, object addin, ref Array them) { Word = app; ((dynamic)addin).Object = this; }
    void IDTExtensibility2.OnDisconnection(int cach, ref Array them) { Don(); }
    void IDTExtensibility2.OnAddInsUpdate(ref Array them) { }
    void IDTExtensibility2.OnStartupComplete(ref Array them) { }
    void IDTExtensibility2.OnBeginShutdown(ref Array them) { Don(); }

    // Gỡ khung và trả hết đối tượng cho Word trước khi Word tắt
    void Don()
    {
        KhungDocAnh.DungHet = true;
        foreach (dynamic k in khung) { try { k.Delete(); } catch (COMException) { } catch (InvalidComObjectException) { } Tha(k); }
        khung.Clear(); Tha(xuong); xuong = null; Tha(Word); Word = null;
        GC.Collect(); GC.WaitForPendingFinalizers();
    }

    static void Tha(object o) { if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o); }
    void ICustomTaskPaneConsumer.CTPFactoryAvailable(object x) { xuong = x; }

    // Mỗi cửa sổ Word một khung. Trả về "" là xong, không thì là lời báo.
    public string Mo()
    {
        try
        {
            if (xuong == null) return "Word chưa sẵn sàng mở khung. Đóng Word, mở lại rồi thử lần nữa.";
            if (Word.Documents.Count == 0) Word.Documents.Add();
            int cua = Word.ActiveWindow.Hwnd;
            foreach (dynamic k in khung.ToArray())
            {
                try { if (k.Window.Hwnd == cua) { k.Visible = true; return ""; } }
                catch (COMException) { khung.Remove(k); }                    // cửa sổ đó đã đóng
            }
            dynamic moi = xuong.CreateCTP("ND30.KhungDocAnh", "Ảnh thành văn bản", Word.ActiveWindow);
            moi.Width = 600;
            moi.Visible = true;
            khung.Add(moi);
            return "";
        }
        catch (Exception e) { return "Không mở được khung đọc ảnh: " + e.Message; }
    }

    // Để bài tự kiểm chạy không cần bấm chuột: đọc rồi đưa vào Word như khi bấm nút
    public string Thu(string tep, bool xuLy)
    {
        try { KhungDocAnh.DuaVao(DocAnh.Doc(tep.Split('|'), null), xuLy); return ""; }
        catch (Exception e) { return DocAnh.LoiBao(e); }
    }
}

// Mỗi dòng một hàng: trái là ảnh gốc, giữa là chữ đọc được, sửa thẳng trong ô
[ComVisible(true), Guid("6D8F3C52-0E0B-4C56-9A53-2D1F7C3B3002"), ProgId("ND30.KhungDocAnh"), ClassInterface(ClassInterfaceType.AutoDispatch)]
public class KhungDocAnh : UserControl
{
    internal static volatile bool DungHet;
    static readonly Color XANH = Color.FromArgb(29, 75, 143);
    List<Trang> trang; bool dangDoc; volatile bool dung;
    readonly DataGridView bang = new DataGridView();
    readonly Label loi = new Label();
    readonly CheckBox chiNghi = new CheckBox(), xuLy = new CheckBox();
    readonly Button chon = new Button(), dua = new Button();

    public KhungDocAnh()
    {
        Font = new Font("Segoe UI", 9.75f);
        AutoScaleDimensions = new SizeF(96, 96); AutoScaleMode = AutoScaleMode.Dpi;
        Size = new Size(600, 700); BackColor = Color.White; ForeColor = Color.FromArgb(32, 36, 44);   // Word nền tối thì màu chữ mặc định là trắng

        var tren = new Panel { Dock = DockStyle.Top, Height = 104 };
        Nut(chon, "&Chọn ảnh hoặc PDF…", true); chon.SetBounds(12, 12, 190, 34);
        loi.SetBounds(12, 52, 570, 48); loi.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
        tren.Size = new Size(600, 104); tren.Controls.AddRange(new Control[] { chon, loi });

        var duoi = new Panel { Dock = DockStyle.Bottom }; duoi.Size = new Size(600, 80);
        chiNghi.Text = "Chỉ hiện dòng cần &xem kỹ"; chiNghi.SetBounds(12, 8, 260, 26);
        xuLy.Text = "Xử lý &thể thức luôn"; xuLy.SetBounds(12, 40, 220, 28); xuLy.Checked = true;
        Nut(dua, "Đưa vào &Word", true); dua.SetBounds(440, 34, 148, 34); dua.Anchor = AnchorStyles.Right | AnchorStyles.Top;
        duoi.Controls.AddRange(new Control[] { chiNghi, xuLy, dua });

        bang.Dock = DockStyle.Fill; bang.BackgroundColor = Color.White; bang.BorderStyle = BorderStyle.None; bang.AccessibleName = "Các dòng đọc được";
        bang.AllowUserToAddRows = bang.AllowUserToDeleteRows = bang.AllowUserToResizeRows = false; bang.MultiSelect = false;
        bang.RowHeadersVisible = false; bang.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize; bang.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        bang.EditMode = DataGridViewEditMode.EditOnEnter; bang.GridColor = Color.FromArgb(226, 230, 236);
        bang.DefaultCellStyle.SelectionBackColor = Color.FromArgb(226, 236, 250); bang.DefaultCellStyle.SelectionForeColor = Color.Black;
        bang.Columns.Add(new DataGridViewImageColumn { HeaderText = "Ảnh gốc", ImageLayout = DataGridViewImageCellLayout.Zoom, FillWeight = 40 });
        bang.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Chữ đọc được, bấm vào để sửa", FillWeight = 40 });
        bang.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Xem kỹ", ReadOnly = true, FillWeight = 20 });
        foreach (DataGridViewColumn c in bang.Columns) { c.SortMode = DataGridViewColumnSortMode.NotSortable; c.DefaultCellStyle.WrapMode = DataGridViewTriState.True; }
        bang.Columns[2].DefaultCellStyle.Font = new Font("Segoe UI", 8.25f);
        Controls.Add(bang); Controls.Add(duoi); Controls.Add(tren);
        Dat(false, "Nhận ảnh chụp, ảnh scan (JPG, PNG, TIFF) và PDF. Đọc ngay trên máy, không gửi đi đâu.");

        chon.Click += (o, e) => { if (dangDoc) { dung = true; loi.Text = "Đang dừng…"; } else Chon(); };
        chiNghi.CheckedChanged += (o, e) => { bang.EndEdit(); bang.CurrentCell = null; foreach (DataGridViewRow r in bang.Rows) r.Visible = !chiNghi.Checked || ((Dong)r.Tag).Nghi != ""; };
        bang.CellEndEdit += (o, e) => { var r = bang.Rows[e.RowIndex]; string s = ("" + r.Cells[1].Value).Trim(); var d = (Dong)r.Tag; if (s != d.ToString()) d.Sua = s; };
        dua.Click += (o, e) =>
        {
            bang.EndEdit(); dua.Enabled = false;
            // Xử lý xong cú bấm, trả tiêu điểm cho trang rồi mới tạo văn bản.
            Goi(() =>
            {
                try { NoiVoiWord.Word.ActiveWindow.SetFocus(); if (!DuaVao(trang, xuLy.Checked) && xuLy.Checked) loi.Text = "Trang này không có Quốc hiệu hay tiêu đề của Đảng nên giữ như bản giấy, không ép vào khung. Vẫn muốn ép thì bấm Xử lý trên tab Thể thức."; }
                catch (Exception x) { Bao(DocAnh.LoiBao(x)); }
                finally { dua.Enabled = true; }
            });
        };
        Disposed += (o, e) => dung = true;
    }

    static void Nut(Button b, string chu, bool chinh)
    {
        b.Text = chu; b.FlatStyle = FlatStyle.Flat; b.BackColor = XANH; b.ForeColor = Color.White; b.FlatAppearance.BorderColor = XANH;
        b.EnabledChanged += (o, e) => { b.BackColor = b.Enabled ? XANH : Color.FromArgb(214, 219, 227); b.FlatAppearance.BorderColor = b.BackColor; };
    }

    void Dat(bool co, string s) { dua.Enabled = chiNghi.Enabled = co; loi.Text = s; loi.ForeColor = Color.FromArgb(60, 66, 76); }
    void Bao(string s) { loi.Text = s; loi.ForeColor = Color.FromArgb(176, 32, 32); }

    void Chon()
    {
        using (var h = new OpenFileDialog { Title = "Chọn ảnh hoặc PDF. Nhiều trang thì đặt tên file theo thứ tự", Multiselect = true, Filter = "Ảnh và PDF|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.pdf" })
            if (h.ShowDialog(this) == DialogResult.OK) Doc(h.FileNames);
    }

    void Doc(string[] tep)
    {
        bang.EndEdit(); bang.Rows.Clear(); trang = null; dung = false; dangDoc = true;
        chiNghi.Checked = false;
        Dat(false, "Đang mở file…"); chon.Text = "&Dừng";
        Task.Factory.StartNew(() => DocAnh.Doc(tep, (i, n) => { Goi(() => loi.Text = "Đang đọc trang " + i + "/" + n + ", mỗi trang vài giây. Bạn vẫn soạn thảo được bình thường."); return !dung && !DungHet; }))
            .ContinueWith(t => Goi(() => Xong(t)));
    }

    // Khung có thể đã đóng khi đang đọc dở
    void Goi(Action a)
    {
        try { if (IsHandleCreated && !IsDisposed) BeginInvoke(a); } catch (InvalidOperationException) { }
    }

    void Xong(Task<List<Trang>> t)
    {
        dangDoc = false; chon.Text = "&Chọn ảnh hoặc PDF…";
        if (t.Exception != null)
        {
            if (t.Exception.Flatten().InnerExceptions[0] is OperationCanceledException) Dat(false, "Đã dừng."); else Bao(DocAnh.LoiBao(t.Exception));
            return;
        }
        trang = t.Result;
        using (var g = CreateGraphics()) bang.RowTemplate.MinimumHeight = (int)(42 * g.DpiX / 96);
        bang.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        int tay = 0;
        for (int i = 0; i < trang.Count; i++)
            foreach (var d in trang[i].Ds)
            {
                var r = bang.Rows[bang.Rows.Add(d.Anh, d.ToString(), d.Nghi)];
                r.Tag = d;
                r.Cells[0].ToolTipText = "Trang " + (i + 1) + (d.Cho != "" ? ". " + d.Cho : "");
                if (d.Nghi != "") r.Cells[2].Style.BackColor = Color.FromArgb(255, 244, 214);
                if (d.ToString().Contains("……")) { tay++; r.Cells[1].Style.BackColor = Color.FromArgb(255, 244, 214); }
            }
        Dat(true, "Dò lại với ảnh, nhất là số, ngày tháng, tên người. Dòng thừa thì xóa trắng."
            + (tay > 0 ? "\nCó " + tay + " dòng viết tay hoặc bỏ trống, hiện là “……”: nhìn ảnh rồi gõ vào." : ""));
    }

    // Trả về true nếu đã xử lý theo khung
    internal static bool DuaVao(List<Trang> trang, bool xuLy)
    {
        string tam = Path.Combine(Path.GetTempPath(), "nd30-" + Guid.NewGuid().ToString("N") + ".docx");
        DocAnh.GhiDocx(tam, trang);
        try
        {
            // Mở thành văn bản mới chưa đặt tên, người dùng tự lưu
            dynamic v = NoiVoiWord.Word.Documents.Add(tam);
            v.AttachedTemplate = "";
            v.Activate();
            Marshal.ReleaseComObject(v);
        }
        finally { try { File.Delete(tam); } catch (IOException) { } }
        if (!xuLy || !DocAnh.LaVanBan(trang)) return false;
        NoiVoiWord.Word.Run("XuLyTuAnh");
        return true;
    }
}
