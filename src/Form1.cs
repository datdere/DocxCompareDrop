using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.IO.Packaging;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace DocxCompareDrop;

public class Form1 : Form
{
	private string originalPath = "";

	private string revisedPath = "";

	// ── Modern minimal · light palette (목업 #3072C1 기준) ─────────────
	private static readonly Color ColorBg = Color.FromArgb(251, 252, 254);

	private static readonly Color ColorCard = Color.White;

	private static readonly Color ColorCardIdle = Color.FromArgb(246, 249, 255);

	private static readonly Color ColorCardHover = Color.FromArgb(240, 245, 252);

	private static readonly Color ColorCardOk = Color.FromArgb(240, 249, 243);

	private static readonly Color ColorAccent = Color.FromArgb(48, 114, 193);

	private static readonly Color ColorAccentHover = Color.FromArgb(40, 98, 168);

	private static readonly Color ColorAccentDisabled = Color.FromArgb(174, 200, 228);

	private static readonly Color ColorResetBorder = Color.FromArgb(213, 218, 227);

	private static readonly Color ColorBorderIdle = Color.FromArgb(205, 213, 225);

	private static readonly Color ColorBorderHover = Color.FromArgb(48, 114, 193);

	private static readonly Color ColorBorderOk = Color.FromArgb(52, 199, 123);

	private static readonly Color ColorTextPrimary = Color.FromArgb(31, 41, 55);

	private static readonly Color ColorTextSecondary = Color.FromArgb(107, 114, 128);

	private static readonly Color ColorTextHint = Color.FromArgb(154, 163, 178);

	private static readonly Color ColorTextOk = Color.FromArgb(21, 128, 61);

	private static readonly Color ColorIconStroke = Color.FromArgb(183, 192, 206);

	private static readonly Color ColorIconGray = Color.FromArgb(196, 203, 214);

	private static readonly Color ColorIconRed = Color.FromArgb(240, 113, 113);

	private static readonly Color ColorIconGreen = Color.FromArgb(53, 192, 122);

	private IContainer components;

	private Label lblTitle;

	private Label lblSubtitle;

	private Panel pnlOriginal;

	private Label lblOriginalTitle;

	private Label lblOriginalHint;

	private Panel pnlRevised;

	private Label lblRevisedTitle;

	private Label lblRevisedHint;

	private Label lblArrow;

	private Button btnSelect;

	private Button btnReset;

	private Label lblStatus;

	public Form1()
	{
		InitializeComponent();
		LoadAppIcon();
		AttachEvents();
		ResetUI();
	}

	private void LoadAppIcon()
	{
		try
		{
			using Stream? s = typeof(Form1).Assembly.GetManifestResourceStream("DocxCompareDrop.app.ico");
			if (s != null)
			{
				this.Icon = new Icon(s);
			}
		}
		catch
		{
		}
	}

	private int Scale(int logical)
	{
		return (int)Math.Round((double)logical * DeviceDpi / 96.0);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ApplyRoundedRegion(pnlOriginal, 12);
		ApplyRoundedRegion(pnlRevised, 12);
	}

	private void ApplyRoundedRegion(Control ctrl, int logicalRadius)
	{
		int radius = Scale(logicalRadius);
		using GraphicsPath path = RoundedPath(new Rectangle(0, 0, ctrl.Width, ctrl.Height), radius);
		ctrl.Region = new Region(path);
	}

	private static GraphicsPath RoundedPath(Rectangle r, int radius)
	{
		GraphicsPath path = new GraphicsPath();
		int d = radius * 2;
		if (d <= 0)
		{
			path.AddRectangle(r);
			path.CloseFigure();
			return path;
		}
		path.AddArc(r.X, r.Y, d, d, 180f, 90f);
		path.AddArc(r.Right - d, r.Y, d, d, 270f, 90f);
		path.AddArc(r.Right - d, r.Bottom - d, d, d, 0f, 90f);
		path.AddArc(r.X, r.Bottom - d, d, d, 90f, 90f);
		path.CloseFigure();
		return path;
	}

	private void AttachEvents()
	{
		AttachDropToPanel(pnlOriginal, OnDropOriginal, delegate { BrowseFor(isOriginal: true); });
		AttachDropToPanel(pnlRevised, OnDropRevised, delegate { BrowseFor(isOriginal: false); });
		btnSelect.Click += async delegate
		{
			await RunCompareAsync();
		};
		btnSelect.Paint += Button_Paint;
		btnSelect.MouseEnter += delegate
		{
			if (btnSelect.Enabled)
			{
				btnSelect.BackColor = ColorAccentHover;
			}
		};
		btnSelect.MouseLeave += delegate
		{
			if (btnSelect.Enabled)
			{
				btnSelect.BackColor = ColorAccent;
			}
		};
		btnReset.Paint += Button_Paint;
		btnReset.Click += delegate
		{
			ResetUI();
		};
		btnReset.MouseEnter += delegate
		{
			btnReset.BackColor = Color.FromArgb(247, 249, 252);
		};
		btnReset.MouseLeave += delegate
		{
			btnReset.BackColor = ColorCard;
		};
	}

	private void AttachDropToPanel(Panel panel, Action<DragEventArgs> dropAction, EventHandler clickAction)
	{
		panel.AllowDrop = true;
		panel.Cursor = Cursors.Hand;
		panel.DragEnter += delegate(object? _, DragEventArgs e)
		{
			OnDragEnterPanel(panel, e);
		};
		panel.DragLeave += delegate
		{
			SetPanelState(panel, hover: false, IsConfirmed(panel));
		};
		panel.DragDrop += delegate(object? _, DragEventArgs e)
		{
			dropAction(e);
		};
		panel.Click += clickAction;
		panel.Paint += DropPanel_Paint;
		foreach (Control control in panel.Controls)
		{
			control.AllowDrop = true;
			control.Cursor = Cursors.Hand;
			control.DragEnter += delegate(object? _, DragEventArgs e)
			{
				OnDragEnterPanel(panel, e);
			};
			control.DragLeave += delegate
			{
				Point pt = panel.PointToClient(System.Windows.Forms.Cursor.Position);
				if (!panel.ClientRectangle.Contains(pt))
				{
					SetPanelState(panel, hover: false, IsConfirmed(panel));
				}
			};
			control.DragDrop += delegate(object? _, DragEventArgs e)
			{
				dropAction(e);
			};
			control.Click += clickAction;
		}
	}

	private bool IsConfirmed(Panel panel)
	{
		if (panel == pnlOriginal)
		{
			return !string.IsNullOrEmpty(originalPath);
		}
		if (panel == pnlRevised)
		{
			return !string.IsNullOrEmpty(revisedPath);
		}
		return false;
	}

	private void BrowseFor(bool isOriginal)
	{
		using OpenFileDialog dlg = new OpenFileDialog
		{
			Title = isOriginal ? "원본 문서 선택" : "수정본 문서 선택",
			Filter = "Word 문서 (*.docx)|*.docx",
			CheckFileExists = true
		};
		if (dlg.ShowDialog(this) == DialogResult.OK)
		{
			if (isOriginal)
			{
				SetOriginal(dlg.FileName);
			}
			else
			{
				SetRevised(dlg.FileName);
			}
		}
	}

	private void ResetUI()
	{
		originalPath = "";
		revisedPath = "";
		SetPanelState(pnlOriginal, hover: false, confirmed: false);
		SetPanelState(pnlRevised, hover: false, confirmed: false);
		lblOriginalTitle.Text = "원본 파일";
		lblOriginalTitle.ForeColor = ColorTextPrimary;
		lblOriginalHint.Text = "여기에 드롭 · .docx";
		lblRevisedTitle.Text = "수정본 파일";
		lblRevisedTitle.ForeColor = ColorTextPrimary;
		lblRevisedHint.Text = "여기에 드롭 · .docx";
		btnSelect.Enabled = false;
		btnSelect.BackColor = ColorAccentDisabled;
		btnReset.Enabled = true;
		SetStatus("파일 두 개를 넣으면 비교할 수 있어요", isError: false);
	}

	private void SetPanelState(Panel panel, bool hover, bool confirmed)
	{
		if (confirmed)
		{
			panel.BackColor = ColorCardOk;
		}
		else
		{
			panel.BackColor = (hover ? ColorCardHover : ColorCardIdle);
		}
		panel.Tag = (confirmed ? "ok" : (hover ? "hover" : "idle"));
		panel.Invalidate();
	}

	private void SetOriginal(string path)
	{
		if (!IsDocx(path))
		{
			MessageBox.Show(this, "원본에는 .docx 파일만 넣을 수 있어요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			return;
		}
		originalPath = path;
		lblOriginalTitle.Text = ShortName(Path.GetFileName(path));
		lblOriginalTitle.ForeColor = ColorTextOk;
		lblOriginalHint.Text = "다시 선택하려면 클릭";
		SetPanelState(pnlOriginal, hover: false, confirmed: true);
		UpdateState();
	}

	private void SetRevised(string path)
	{
		if (!IsDocx(path))
		{
			MessageBox.Show(this, "수정본에는 .docx 파일만 넣을 수 있어요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			return;
		}
		revisedPath = path;
		lblRevisedTitle.Text = ShortName(Path.GetFileName(path));
		lblRevisedTitle.ForeColor = ColorTextOk;
		lblRevisedHint.Text = "다시 선택하려면 클릭";
		SetPanelState(pnlRevised, hover: false, confirmed: true);
		UpdateState();
	}

	private void UpdateState()
	{
		bool hasOrig = !string.IsNullOrEmpty(originalPath);
		bool hasRev = !string.IsNullOrEmpty(revisedPath);
		if (hasOrig && hasRev)
		{
			SetStatus("준비 완료 — '비교 실행'을 누르세요 (Enter)", isError: false);
			btnSelect.Enabled = true;
			btnSelect.BackColor = ColorAccent;
		}
		else if (hasOrig)
		{
			SetStatus("원본 선택 완료 — 수정본을 넣으세요", isError: false);
			btnSelect.Enabled = false;
			btnSelect.BackColor = ColorAccentDisabled;
		}
		else if (hasRev)
		{
			SetStatus("수정본 선택 완료 — 원본을 넣으세요", isError: false);
			btnSelect.Enabled = false;
			btnSelect.BackColor = ColorAccentDisabled;
		}
		else
		{
			SetStatus("파일 두 개를 넣으면 비교할 수 있어요", isError: false);
			btnSelect.Enabled = false;
			btnSelect.BackColor = ColorAccentDisabled;
		}
	}

	private void SetStatus(string text, bool isError)
	{
		lblStatus.Text = text;
		lblStatus.ForeColor = (isError ? Color.FromArgb(200, 55, 55) : ColorTextHint);
	}

	private void OnDragEnterPanel(Panel panel, DragEventArgs e)
	{
		if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
		{
			e.Effect = DragDropEffects.Copy;
			SetPanelState(panel, hover: true, IsConfirmed(panel));
		}
		else
		{
			e.Effect = DragDropEffects.None;
		}
	}

	private void OnDropOriginal(DragEventArgs e)
	{
		string? text = ExtractSinglePath(e);
		if (text == null)
		{
			SetPanelState(pnlOriginal, hover: false, IsConfirmed(pnlOriginal));
			return;
		}
		SetOriginal(text);
	}

	private void OnDropRevised(DragEventArgs e)
	{
		string? text = ExtractSinglePath(e);
		if (text == null)
		{
			SetPanelState(pnlRevised, hover: false, IsConfirmed(pnlRevised));
			return;
		}
		SetRevised(text);
	}

	private async Task RunCompareAsync()
	{
		if (!File.Exists(originalPath) || !File.Exists(revisedPath))
		{
			MessageBox.Show(this, "파일 경로가 올바르지 않습니다. 다시 넣어 주세요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			ResetUI();
			return;
		}
		if (string.Equals(Path.GetFullPath(originalPath), Path.GetFullPath(revisedPath), StringComparison.OrdinalIgnoreCase))
		{
			MessageBox.Show(this, "원본과 수정본이 같은 파일입니다.\n서로 다른 두 문서를 넣어 주세요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			return;
		}
		btnSelect.Enabled = false;
		btnSelect.BackColor = ColorAccentDisabled;
		btnReset.Enabled = false;
		SetStatus("비교 중… 문서 크기에 따라 시간이 걸릴 수 있습니다.", isError: false);
		Cursor = Cursors.WaitCursor;
		try
		{
			string text = await RunInStaThread(() => CompareWithWordDynamic(originalPath, revisedPath));
			SetStatus("완료: " + text, isError: false);
			BringSelfToFront();
			DialogResult r = MessageBox.Show(this, "비교본이 저장되었습니다.\n\n" + text + "\n\n결과 파일을 여시겠어요?", "완료", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
			if (r == DialogResult.Yes)
			{
				try
				{
					Process.Start(new ProcessStartInfo(text) { UseShellExecute = true });
				}
				catch
				{
				}
			}
		}
		catch (Exception ex)
		{
			SetStatus("오류 발생: " + ex.Message, isError: true);
			BringSelfToFront();
			MessageBox.Show(this, "오류:\n" + ex.Message, "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Hand);
		}
		finally
		{
			Cursor = Cursors.Default;
			btnReset.Enabled = true;
			UpdateState();
		}
	}

	private void BringSelfToFront()
	{
		try
		{
			if (WindowState == FormWindowState.Minimized)
			{
				WindowState = FormWindowState.Normal;
			}
			Show();
			Activate();
			// TopMost를 잠깐 켰다 꺼서 다른 창(예: Word) 뒤에 있던 본 창과
			// 이어질 완료 대화상자를 확실히 최상단으로 끌어올린다.
			bool prev = TopMost;
			TopMost = true;
			TopMost = prev;
			BringToFront();
		}
		catch
		{
		}
	}

	private void Button_Paint(object? sender, PaintEventArgs e)
	{
		Button b = (Button)sender!;
		Graphics g = e.Graphics;
		g.SmoothingMode = SmoothingMode.AntiAlias;
		g.PixelOffsetMode = PixelOffsetMode.HighQuality;
		// 부모 배경으로 지워 사각 모서리 흔적을 없앤다.
		g.Clear(BackColor);
		Rectangle rf = new Rectangle(0, 0, b.Width - 1, b.Height - 1);
		using (GraphicsPath path = RoundedPath(rf, Scale(8)))
		{
			using (SolidBrush fill = new SolidBrush(b.BackColor))
			{
				g.FillPath(fill, path);
			}
			if (b == btnReset)
			{
				using Pen pen = new Pen(ColorResetBorder, Scale(1));
				g.DrawPath(pen, path);
			}
		}
		Color textColor = (b == btnSelect) ? Color.White : ColorTextPrimary;
		TextRenderer.DrawText(g, b.Text, b.Font, new Rectangle(0, 0, b.Width, b.Height), textColor,
			TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
	}

	private void DropPanel_Paint(object? sender, PaintEventArgs e)
	{
		Panel panel = (Panel)sender!;
		Graphics g = e.Graphics;
		g.SmoothingMode = SmoothingMode.AntiAlias;
		string state = panel.Tag?.ToString() ?? "idle";
		// 테두리
		Color color = state switch
		{
			"ok" => ColorBorderOk,
			"hover" => ColorBorderHover,
			_ => ColorBorderIdle,
		};
		using (Pen pen = new Pen(color, Scale(state == "ok" ? 2 : 1)))
		{
			if (state != "ok")
			{
				pen.DashStyle = DashStyle.Dash;
				pen.DashPattern = new float[] { 4f, 3f };
			}
			int inset = Scale(1);
			int radius = Scale(11);
			Rectangle r = new Rectangle(inset, inset, panel.Width - inset * 2 - 1, panel.Height - inset * 2 - 1);
			using GraphicsPath path = RoundedPath(r, radius);
			g.DrawPath(pen, path);
		}
		// 아이콘
		if (state == "ok")
		{
			DrawCheckIcon(g, panel.Width);
		}
		else
		{
			DrawDocIcon(g, panel.Width, panel == pnlRevised);
		}
	}

	private void DrawDocIcon(Graphics g, int panelWidth, bool revised)
	{
		int w = Scale(44);
		int h = Scale(56);
		int x = panelWidth / 2 - w / 2;
		int y = Scale(30);
		using (Pen stroke = new Pen(ColorIconStroke, Scale(2)) { LineJoin = LineJoin.Round })
		using (GraphicsPath body = RoundedPath(new Rectangle(x, y, w, h), Scale(7)))
		{
			g.DrawPath(stroke, body);
		}
		int lineLeft = x + Scale(10);
		int lineRight = x + w - Scale(10);
		int ly = y + Scale(16);
		int gap = Scale(11);
		Color[] colors = revised
			? new[] { ColorIconRed, ColorIconGreen, ColorIconGray }
			: new[] { ColorIconGray, ColorIconGray, ColorIconGray };
		int[] rightPad = { 0, Scale(8), Scale(3) };
		for (int i = 0; i < 3; i++)
		{
			using Pen p = new Pen(colors[i], Scale(2)) { StartCap = LineCap.Round, EndCap = LineCap.Round };
			g.DrawLine(p, lineLeft, ly + i * gap, lineRight - rightPad[i], ly + i * gap);
		}
	}

	private void DrawCheckIcon(Graphics g, int panelWidth)
	{
		int d = Scale(46);
		int x = panelWidth / 2 - d / 2;
		int y = Scale(28);
		using (SolidBrush fill = new SolidBrush(ColorBorderOk))
		{
			g.FillEllipse(fill, x, y, d, d);
		}
		using Pen pen = new Pen(Color.White, Scale(3)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
		int cx = x + d / 2;
		int cy = y + d / 2;
		Point p1 = new Point(cx - Scale(9), cy + Scale(1));
		Point p2 = new Point(cx - Scale(2), cy + Scale(8));
		Point p3 = new Point(cx + Scale(10), cy - Scale(7));
		g.DrawLines(pen, new[] { p1, p2, p3 });
	}

	private static Task<T> RunInStaThread<T>(Func<T> func)
	{
		TaskCompletionSource<T> tcs = new TaskCompletionSource<T>();
		Thread thread = new Thread((ThreadStart)delegate
		{
			try
			{
				tcs.SetResult(func());
			}
			catch (Exception exception)
			{
				tcs.SetException(exception);
			}
		});
		thread.SetApartmentState(ApartmentState.STA);
		thread.IsBackground = true;
		thread.Start();
		return tcs.Task;
	}

	private static string? ExtractSinglePath(DragEventArgs e)
	{
		if (e.Data == null)
		{
			return null;
		}
		if (!e.Data.GetDataPresent(DataFormats.FileDrop))
		{
			return null;
		}
		string[]? array = (string[]?)e.Data.GetData(DataFormats.FileDrop);
		if (array == null || array.Length == 0)
		{
			return null;
		}
		return array[0];
	}

	private static bool IsDocx(string path)
	{
		return Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase);
	}

	private static string ShortName(string name, int max = 30)
	{
		if (string.IsNullOrEmpty(name))
		{
			return name;
		}
		if (name.Length > max)
		{
			return name.Substring(0, max - 3) + "…";
		}
		return name;
	}

	private static string Sanitize(string name)
	{
		char[] invalidFileNameChars = Path.GetInvalidFileNameChars();
		foreach (char oldChar in invalidFileNameChars)
		{
			name = name.Replace(oldChar, '_');
		}
		return name;
	}

	// Word cannot save (SaveAs2) or reliably open a document whose full path is
	// long ("문자열이 너무 깁니다"). Keep the result path within this many chars so
	// that "결과 열기" in Word also works.
	private const int MaxResultPathLength = 218;

	private static string TruncateName(string s, int max)
	{
		if (max <= 0)
		{
			return "";
		}
		if (s.Length <= max)
		{
			return s;
		}
		int cut = max;
		if (char.IsHighSurrogate(s[cut - 1]))
		{
			cut--;
		}
		// Windows strips trailing spaces/dots from file names.
		return s.Substring(0, cut).TrimEnd(' ', '.');
	}

	private static string BuildResultPath(string directory, string origName, string revName, string stamp)
	{
		string suffix = $"_COMPARE_{stamp}.docx";
		const string sep = "_vs_";
		// directory + "\" + orig + sep + rev + suffix
		int available = MaxResultPathLength - (directory.Length + 1) - sep.Length - suffix.Length;
		if (origName.Length + revName.Length > available)
		{
			const int minSeg = 6;
			if (available >= minSeg * 2)
			{
				int half = available / 2;
				int origMax = half;
				int revMax = available - half;
				// Give unused room of the shorter name to the longer one.
				if (origName.Length < origMax)
				{
					revMax += origMax - origName.Length;
					origMax = origName.Length;
				}
				else if (revName.Length < revMax)
				{
					origMax += revMax - revName.Length;
					revMax = revName.Length;
				}
				origName = TruncateName(origName, origMax);
				revName = TruncateName(revName, revMax);
			}
			else
			{
				// Folder path itself is too long for both names: drop them.
				return Path.Combine(directory, $"COMPARE_{stamp}.docx");
			}
		}
		return Path.Combine(directory, $"{origName}{sep}{revName}{suffix}");
	}

	private static string UniquePath(string path)
	{
		if (!File.Exists(path))
		{
			return path;
		}
		string dir = Path.GetDirectoryName(path)!;
		string stem = Path.GetFileNameWithoutExtension(path);
		string ext = Path.GetExtension(path);
		for (int i = 2; ; i++)
		{
			string candidate = Path.Combine(dir, $"{stem}_{i}{ext}");
			if (!File.Exists(candidate))
			{
				return candidate;
			}
		}
	}

	private static string CompareWithWordDynamic(string original, string revised)
	{
		string? directoryName = Path.GetDirectoryName(original);
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(original);
		string fileNameWithoutExtension2 = Path.GetFileNameWithoutExtension(revised);
		string value = DateTime.Now.ToString("yyyyMMdd_HHmmss");
		string text = BuildResultPath(directoryName!, Sanitize(fileNameWithoutExtension), Sanitize(fileNameWithoutExtension2), value);
		string text2 = Path.Combine(Path.GetTempPath(), "cmp_" + Guid.NewGuid().ToString() + ".docx");
		string text3 = Path.Combine(Path.GetTempPath(), "cmp_" + Guid.NewGuid().ToString() + ".docx");
		// Word saves the result to a short temp path; .NET then moves it to the
		// final location (which may be long, e.g. deep OneDrive folders).
		string tempResult = Path.Combine(Path.GetTempPath(), "cmp_out_" + Guid.NewGuid().ToString() + ".docx");
		File.Copy(original, text2, overwrite: true);
		File.Copy(revised, text3, overwrite: true);
		string text4 = "";
		try
		{
			using Package package = Package.Open(revised, FileMode.Open, FileAccess.Read);
			PackageProperties packageProperties = package.PackageProperties;
			text4 = packageProperties.LastModifiedBy ?? packageProperties.Creator ?? "";
		}
		catch
		{
		}
		if (string.IsNullOrWhiteSpace(text4))
		{
			text4 = "Unknown";
		}
		object? obj2 = null;
		object? obj3 = null;
		object? obj4 = null;
		dynamic? val = null;
		try
		{
			Type? typeFromProgID = Type.GetTypeFromProgID("Word.Application");
			if (typeFromProgID == null)
			{
				throw new Exception("Microsoft Word가 설치되어 있는지 확인해 주세요.");
			}
			obj2 = Activator.CreateInstance(typeFromProgID);
			dynamic val2 = obj2!;
			val2.Visible = false;
			val2.DisplayAlerts = 0;
			dynamic val3 = val2.Documents;
			obj3 = val3.Open(text2, ConfirmConversions: false, ReadOnly: false, AddToRecentFiles: false, Visible: false);
			obj4 = val3.Open(text3, ConfirmConversions: false, ReadOnly: false, AddToRecentFiles: false, Visible: false);
			dynamic val4 = obj3;
			dynamic val5 = obj4;
			try
			{
				val4.AcceptAllRevisions();
			}
			catch
			{
			}
			try
			{
				val5.AcceptAllRevisions();
			}
			catch
			{
			}
			val4.TrackRevisions = false;
			val5.TrackRevisions = false;
			val4.Save();
			val5.Save();
			val = val2.CompareDocuments(OriginalDocument: val4, RevisedDocument: val5, Destination: 2, Granularity: 1, CompareFormatting: true, CompareCaseChanges: true, CompareWhitespace: true, CompareTables: true, CompareHeaders: true, CompareFootnotes: true, CompareTextboxes: true, CompareFields: true, CompareComments: true, CompareMoves: true, RevisedAuthor: text4, IgnoreAllComparisonWarnings: true);
			val.SaveAs2(tempResult, 12);
			// Close before moving: Word keeps the saved file locked while open.
			try
			{
				val.Close(false);
			}
			catch
			{
			}
			ReleaseCom(val);
			val = null;
			text = UniquePath(text);
			File.Move(tempResult, text);
			return text;
		}
		finally
		{
			try
			{
				val?.Close(false);
			}
			catch
			{
			}
			try
			{
				((dynamic?)obj3)?.Close(false);
			}
			catch
			{
			}
			try
			{
				((dynamic?)obj4)?.Close(false);
			}
			catch
			{
			}
			try
			{
				// FIX: prevent Word from silently overwriting the user's customized
				// Normal.dotm on exit. CompareDocuments/CompareFormatting dirties the
				// global template; with DisplayAlerts off, Quit() would save it without
				// asking, resetting the user's default styles/font/macros. Marking the
				// template as already-saved suppresses that write entirely.
				if (obj2 != null)
				{
					((dynamic)obj2).NormalTemplate.Saved = true;
				}
			}
			catch
			{
			}
			try
			{
				((dynamic?)obj2)?.Quit(false);
			}
			catch
			{
			}
			ReleaseCom(val);
			ReleaseCom(obj4);
			ReleaseCom(obj3);
			ReleaseCom(obj2);
			try
			{
				File.Delete(text2);
			}
			catch
			{
			}
			try
			{
				File.Delete(text3);
			}
			catch
			{
			}
			try
			{
				if (File.Exists(tempResult))
				{
					File.Delete(tempResult);
				}
			}
			catch
			{
			}
			GC.Collect();
			GC.WaitForPendingFinalizers();
		}
	}

	private static void ReleaseCom(object? obj)
	{
		if (obj == null)
		{
			return;
		}
		try
		{
			Marshal.FinalReleaseComObject(obj);
		}
		catch
		{
		}
	}

	protected override void Dispose(bool disposing)
	{
		if (disposing && components != null)
		{
			components.Dispose();
		}
		base.Dispose(disposing);
	}

	private void InitializeComponent()
	{
		this.lblTitle = new System.Windows.Forms.Label();
		this.lblSubtitle = new System.Windows.Forms.Label();
		this.pnlOriginal = new System.Windows.Forms.Panel();
		this.lblOriginalTitle = new System.Windows.Forms.Label();
		this.lblOriginalHint = new System.Windows.Forms.Label();
		this.pnlRevised = new System.Windows.Forms.Panel();
		this.lblRevisedTitle = new System.Windows.Forms.Label();
		this.lblRevisedHint = new System.Windows.Forms.Label();
		this.lblArrow = new System.Windows.Forms.Label();
		this.btnSelect = new System.Windows.Forms.Button();
		this.btnReset = new System.Windows.Forms.Button();
		this.lblStatus = new System.Windows.Forms.Label();
		this.pnlOriginal.SuspendLayout();
		this.pnlRevised.SuspendLayout();
		base.SuspendLayout();
		// lblTitle
		this.lblTitle.AutoSize = true;
		this.lblTitle.Font = new System.Drawing.Font("Segoe UI", 15.5f, System.Drawing.FontStyle.Bold);
		this.lblTitle.ForeColor = ColorTextPrimary;
		this.lblTitle.Location = new System.Drawing.Point(26, 18);
		this.lblTitle.Name = "lblTitle";
		this.lblTitle.Text = "두 Word 문서를 비교하세요";
		// lblSubtitle
		this.lblSubtitle.AutoSize = true;
		this.lblSubtitle.Font = new System.Drawing.Font("Segoe UI", 9.75f);
		this.lblSubtitle.ForeColor = ColorTextSecondary;
		this.lblSubtitle.Location = new System.Drawing.Point(28, 52);
		this.lblSubtitle.Name = "lblSubtitle";
		this.lblSubtitle.Text = "원본과 수정본을 드롭하면 변경 내용을 자동으로 찾아냅니다.";
		// pnlOriginal
		this.pnlOriginal.BackColor = ColorCard;
		this.pnlOriginal.Controls.Add(this.lblOriginalTitle);
		this.pnlOriginal.Controls.Add(this.lblOriginalHint);
		this.pnlOriginal.Location = new System.Drawing.Point(28, 88);
		this.pnlOriginal.Name = "pnlOriginal";
		this.pnlOriginal.Size = new System.Drawing.Size(300, 176);
		// lblOriginalTitle
		this.lblOriginalTitle.BackColor = System.Drawing.Color.Transparent;
		this.lblOriginalTitle.Font = new System.Drawing.Font("Segoe UI", 10.5f, System.Drawing.FontStyle.Bold);
		this.lblOriginalTitle.ForeColor = ColorTextPrimary;
		this.lblOriginalTitle.Location = new System.Drawing.Point(10, 108);
		this.lblOriginalTitle.Name = "lblOriginalTitle";
		this.lblOriginalTitle.Size = new System.Drawing.Size(280, 26);
		this.lblOriginalTitle.Text = "원본 파일";
		this.lblOriginalTitle.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		// lblOriginalHint
		this.lblOriginalHint.BackColor = System.Drawing.Color.Transparent;
		this.lblOriginalHint.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.lblOriginalHint.ForeColor = ColorTextHint;
		this.lblOriginalHint.Location = new System.Drawing.Point(10, 134);
		this.lblOriginalHint.Name = "lblOriginalHint";
		this.lblOriginalHint.Size = new System.Drawing.Size(280, 22);
		this.lblOriginalHint.Text = "여기에 드롭 · .docx";
		this.lblOriginalHint.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		// pnlRevised
		this.pnlRevised.BackColor = ColorCard;
		this.pnlRevised.Controls.Add(this.lblRevisedTitle);
		this.pnlRevised.Controls.Add(this.lblRevisedHint);
		this.pnlRevised.Location = new System.Drawing.Point(368, 88);
		this.pnlRevised.Name = "pnlRevised";
		this.pnlRevised.Size = new System.Drawing.Size(300, 176);
		// lblRevisedTitle
		this.lblRevisedTitle.BackColor = System.Drawing.Color.Transparent;
		this.lblRevisedTitle.Font = new System.Drawing.Font("Segoe UI", 10.5f, System.Drawing.FontStyle.Bold);
		this.lblRevisedTitle.ForeColor = ColorTextPrimary;
		this.lblRevisedTitle.Location = new System.Drawing.Point(10, 108);
		this.lblRevisedTitle.Name = "lblRevisedTitle";
		this.lblRevisedTitle.Size = new System.Drawing.Size(280, 26);
		this.lblRevisedTitle.Text = "수정본 파일";
		this.lblRevisedTitle.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		// lblRevisedHint
		this.lblRevisedHint.BackColor = System.Drawing.Color.Transparent;
		this.lblRevisedHint.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.lblRevisedHint.ForeColor = ColorTextHint;
		this.lblRevisedHint.Location = new System.Drawing.Point(10, 134);
		this.lblRevisedHint.Name = "lblRevisedHint";
		this.lblRevisedHint.Size = new System.Drawing.Size(280, 22);
		this.lblRevisedHint.Text = "여기에 드롭 · .docx";
		this.lblRevisedHint.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		// lblArrow
		this.lblArrow.Font = new System.Drawing.Font("Segoe UI", 16f);
		this.lblArrow.ForeColor = ColorTextHint;
		this.lblArrow.Location = new System.Drawing.Point(328, 88);
		this.lblArrow.Name = "lblArrow";
		this.lblArrow.Size = new System.Drawing.Size(40, 176);
		this.lblArrow.Text = "→";
		this.lblArrow.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		// lblStatus
		this.lblStatus.AutoSize = false;
		this.lblStatus.Font = new System.Drawing.Font("Segoe UI", 9.25f);
		this.lblStatus.ForeColor = ColorTextHint;
		this.lblStatus.Location = new System.Drawing.Point(28, 288);
		this.lblStatus.Name = "lblStatus";
		this.lblStatus.Size = new System.Drawing.Size(340, 40);
		this.lblStatus.Text = "파일 두 개를 넣으면 비교할 수 있어요";
		this.lblStatus.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
		// btnReset
		this.btnReset.BackColor = ColorCard;
		this.btnReset.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnReset.FlatAppearance.BorderSize = 0;
		this.btnReset.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnReset.Font = new System.Drawing.Font("Segoe UI", 9.75f);
		this.btnReset.ForeColor = ColorTextPrimary;
		this.btnReset.Location = new System.Drawing.Point(468, 286);
		this.btnReset.Name = "btnReset";
		this.btnReset.Size = new System.Drawing.Size(92, 42);
		this.btnReset.Text = "초기화";
		this.btnReset.UseVisualStyleBackColor = false;
		// btnSelect
		this.btnSelect.BackColor = ColorAccentDisabled;
		this.btnSelect.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnSelect.Enabled = false;
		this.btnSelect.FlatAppearance.BorderSize = 0;
		this.btnSelect.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnSelect.Font = new System.Drawing.Font("Segoe UI", 10f, System.Drawing.FontStyle.Bold);
		this.btnSelect.ForeColor = System.Drawing.Color.White;
		this.btnSelect.Location = new System.Drawing.Point(572, 286);
		this.btnSelect.Name = "btnSelect";
		this.btnSelect.Size = new System.Drawing.Size(96, 42);
		this.btnSelect.Text = "비교 실행";
		this.btnSelect.UseVisualStyleBackColor = false;
		// Form1
		base.AutoScaleDimensions = new System.Drawing.SizeF(96f, 96f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
		this.BackColor = ColorBg;
		base.ClientSize = new System.Drawing.Size(696, 350);
		base.Controls.Add(this.lblTitle);
		base.Controls.Add(this.lblSubtitle);
		base.Controls.Add(this.pnlOriginal);
		base.Controls.Add(this.lblArrow);
		base.Controls.Add(this.pnlRevised);
		base.Controls.Add(this.lblStatus);
		base.Controls.Add(this.btnReset);
		base.Controls.Add(this.btnSelect);
		this.Font = new System.Drawing.Font("Segoe UI", 9.5f);
		base.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
		base.MaximizeBox = false;
		base.Name = "Form1";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
		this.Text = "DOCX Compare";
		base.AcceptButton = this.btnSelect;
		base.CancelButton = this.btnReset;
		this.pnlOriginal.ResumeLayout(false);
		this.pnlRevised.ResumeLayout(false);
		base.ResumeLayout(false);
		base.PerformLayout();
	}
}
