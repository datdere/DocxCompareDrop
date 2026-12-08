using System;
using System.ComponentModel;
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

	private static readonly Color ColorPrimary = Color.FromArgb(30, 80, 150);

	private static readonly Color ColorPrimaryHov = Color.FromArgb(20, 60, 120);

	private static readonly Color ColorDropIdle = Color.White;

	private static readonly Color ColorDropHover = Color.FromArgb(235, 243, 255);

	private static readonly Color ColorDropOk = Color.FromArgb(230, 248, 237);

	private static readonly Color ColorBorderIdle = Color.FromArgb(180, 200, 230);

	private static readonly Color ColorBorderOk = Color.FromArgb(50, 180, 100);

	private IContainer components;

	private Panel pnlHeader;

	private Label lblTitle;

	private Label lblSubtitle;

	private Panel pnlOriginal;

	private Label lblOriginalIcon;

	private Label lblOriginalText;

	private Panel pnlRevised;

	private Label lblRevisedIcon;

	private Label lblRevisedText;

	private Label lblArrow;

	private Button btnSelect;

	private Button btnReset;

	private Label lblStatus;

	public Form1()
	{
		InitializeComponent();
		AttachEvents();
		ResetUI();
	}

	private void AttachEvents()
	{
		AttachDropToPanel(pnlOriginal, OnDropOriginal);
		AttachDropToPanel(pnlRevised, OnDropRevised);
		btnSelect.Click += async delegate
		{
			await RunCompareAsync();
		};
		btnSelect.MouseEnter += delegate
		{
			if (btnSelect.Enabled)
			{
				btnSelect.BackColor = ColorPrimaryHov;
			}
		};
		btnSelect.MouseLeave += delegate
		{
			if (btnSelect.Enabled)
			{
				btnSelect.BackColor = ColorPrimary;
			}
		};
		btnReset.Click += delegate
		{
			ResetUI();
		};
		btnReset.MouseEnter += delegate
		{
			btnReset.BackColor = Color.FromArgb(240, 244, 248);
		};
		btnReset.MouseLeave += delegate
		{
			btnReset.BackColor = Color.White;
		};
	}

	private void AttachDropToPanel(Panel panel, Action<DragEventArgs> dropAction)
	{
		panel.AllowDrop = true;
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
		foreach (Control control in panel.Controls)
		{
			control.AllowDrop = true;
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
		}
		panel.Paint += DropPanel_Paint;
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

	private void ResetUI()
	{
		originalPath = "";
		revisedPath = "";
		SetPanelState(pnlOriginal, hover: false, confirmed: false);
		SetPanelState(pnlRevised, hover: false, confirmed: false);
		lblOriginalIcon.Text = "\ud83d\udcc4";
		lblOriginalText.Text = "원본 파일을 여기에 드롭\n(.docx)";
		lblOriginalText.ForeColor = Color.FromArgb(100, 120, 150);
		lblRevisedIcon.Text = "\ud83d\udcdd";
		lblRevisedText.Text = "수정본 파일을 여기에 드롭\n(.docx)";
		lblRevisedText.ForeColor = Color.FromArgb(100, 120, 150);
		btnSelect.Enabled = false;
		btnSelect.BackColor = Color.FromArgb(160, 185, 220);
		btnReset.Enabled = true;
		SetStatus("원본/수정본 파일을 드롭하세요.", isError: false);
	}

	private void SetPanelState(Panel panel, bool hover, bool confirmed)
	{
		if (confirmed)
		{
			panel.BackColor = ColorDropOk;
		}
		else
		{
			panel.BackColor = (hover ? ColorDropHover : ColorDropIdle);
		}
		panel.Tag = (confirmed ? "ok" : (hover ? "hover" : "idle"));
		panel.Invalidate();
	}

	private void UpdateState()
	{
		bool flag = !string.IsNullOrEmpty(originalPath);
		bool flag2 = !string.IsNullOrEmpty(revisedPath);
		if (flag && flag2)
		{
			SetStatus("준비 완료. '비교 실행'을 누르세요.", isError: false);
			btnSelect.Enabled = true;
			btnSelect.BackColor = ColorPrimary;
		}
		else if (flag)
		{
			SetStatus("원본 선택 완료. 수정본을 드롭하세요.", isError: false);
			btnSelect.Enabled = false;
			btnSelect.BackColor = Color.FromArgb(160, 185, 220);
		}
		else if (flag2)
		{
			SetStatus("수정본 선택 완료. 원본을 드롭하세요.", isError: false);
			btnSelect.Enabled = false;
			btnSelect.BackColor = Color.FromArgb(160, 185, 220);
		}
		else
		{
			SetStatus("원본/수정본 파일을 드롭하세요.", isError: false);
			btnSelect.Enabled = false;
			btnSelect.BackColor = Color.FromArgb(160, 185, 220);
		}
	}

	private void SetStatus(string text, bool isError)
	{
		lblStatus.Text = text;
		lblStatus.ForeColor = (isError ? Color.FromArgb(180, 50, 50) : Color.FromArgb(80, 100, 130));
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
		string text = ExtractSinglePath(e);
		if (text == null)
		{
			SetPanelState(pnlOriginal, hover: false, confirmed: false);
			return;
		}
		if (!IsDocx(text))
		{
			MessageBox.Show("원본에는 .docx 파일만 드롭하세요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			SetPanelState(pnlOriginal, hover: false, confirmed: false);
			return;
		}
		originalPath = text;
		lblOriginalIcon.Text = "✅";
		lblOriginalText.Text = ShortName(Path.GetFileName(text));
		lblOriginalText.ForeColor = Color.FromArgb(30, 130, 70);
		SetPanelState(pnlOriginal, hover: false, confirmed: true);
		UpdateState();
	}

	private void OnDropRevised(DragEventArgs e)
	{
		string text = ExtractSinglePath(e);
		if (text == null)
		{
			SetPanelState(pnlRevised, hover: false, confirmed: false);
			return;
		}
		if (!IsDocx(text))
		{
			MessageBox.Show("수정본에는 .docx 파일만 드롭하세요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			SetPanelState(pnlRevised, hover: false, confirmed: false);
			return;
		}
		revisedPath = text;
		lblRevisedIcon.Text = "✅";
		lblRevisedText.Text = ShortName(Path.GetFileName(text));
		lblRevisedText.ForeColor = Color.FromArgb(30, 130, 70);
		SetPanelState(pnlRevised, hover: false, confirmed: true);
		UpdateState();
	}

	private async Task RunCompareAsync()
	{
		if (!File.Exists(originalPath) || !File.Exists(revisedPath))
		{
			MessageBox.Show("파일 경로가 올바르지 않습니다. 다시 드롭하세요.", "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			ResetUI();
			return;
		}
		btnSelect.Enabled = false;
		btnSelect.BackColor = Color.FromArgb(160, 185, 220);
		btnReset.Enabled = false;
		SetStatus("비교 중… 문서 크기에 따라 시간이 걸릴 수 있습니다.", isError: false);
		Cursor = Cursors.WaitCursor;
		try
		{
			string text = await RunInStaThread(() => CompareWithWordDynamic(originalPath, revisedPath));
			SetStatus("완료: " + text, isError: false);
			MessageBox.Show("비교본 저장 완료:\n" + text, "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
		}
		catch (Exception ex)
		{
			SetStatus("오류 발생: " + ex.Message, isError: true);
			MessageBox.Show("오류:\n" + ex.Message, "DOCX Compare", MessageBoxButtons.OK, MessageBoxIcon.Hand);
		}
		finally
		{
			Cursor = Cursors.Default;
			btnReset.Enabled = true;
			UpdateState();
		}
	}

	private void DropPanel_Paint(object sender, PaintEventArgs e)
	{
		Panel panel = (Panel)sender;
		using Pen pen = new Pen((panel.Tag?.ToString() == "ok") ? ColorBorderOk : ColorBorderIdle, 2f);
		pen.DashStyle = DashStyle.Dash;
		e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
		int radius = 10;
		Rectangle r = new Rectangle(2, 2, panel.Width - 5, panel.Height - 5);
		DrawRoundedRect(e.Graphics, pen, r, radius);
	}

	private static void DrawRoundedRect(Graphics g, Pen pen, Rectangle r, int radius)
	{
		using GraphicsPath graphicsPath = new GraphicsPath();
		graphicsPath.AddArc(r.X, r.Y, radius * 2, radius * 2, 180f, 90f);
		graphicsPath.AddArc(r.Right - radius * 2, r.Y, radius * 2, radius * 2, 270f, 90f);
		graphicsPath.AddArc(r.Right - radius * 2, r.Bottom - radius * 2, radius * 2, radius * 2, 0f, 90f);
		graphicsPath.AddArc(r.X, r.Bottom - radius * 2, radius * 2, radius * 2, 90f, 90f);
		graphicsPath.CloseFigure();
		g.DrawPath(pen, graphicsPath);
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
		string[] array = (string[])e.Data.GetData(DataFormats.FileDrop);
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

	private static string ShortName(string name, int max = 38)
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

	private static string CompareWithWordDynamic(string original, string revised)
	{
		string? directoryName = Path.GetDirectoryName(original);
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(original);
		string fileNameWithoutExtension2 = Path.GetFileNameWithoutExtension(revised);
		string value = DateTime.Now.ToString("yyyyMMdd_HHmmss");
		string text = Path.Combine(directoryName, $"{Sanitize(fileNameWithoutExtension)}_vs_{Sanitize(fileNameWithoutExtension2)}_COMPARE_{value}.docx");
		string text2 = Path.Combine(Path.GetTempPath(), "cmp_" + Guid.NewGuid().ToString() + ".docx");
		string text3 = Path.Combine(Path.GetTempPath(), "cmp_" + Guid.NewGuid().ToString() + ".docx");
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
		object obj2 = null;
		object obj3 = null;
		object obj4 = null;
		dynamic val = null;
		try
		{
			Type? typeFromProgID = Type.GetTypeFromProgID("Word.Application");
			if (typeFromProgID == null)
			{
				throw new Exception("Microsoft Word가 설치되어 있는지 확인해 주세요.");
			}
			obj2 = Activator.CreateInstance(typeFromProgID);
			dynamic val2 = obj2;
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
			val = val2.CompareDocuments(OriginalDocument: val4, RevisedDocument: val5, Destination: 2, Granularity: 1, CompareFormatting: true, CompareCaseChanges: true, CompareWhitespace: true, CompareTables: true, CompareHeaders: true, CompareFootnotes: true, CompareTextboxes: true, CompareFields: true, CompareComments: true, CompareMoves: true, RevisedAuthor: text4);
			val.SaveAs2(text, 12);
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
				((dynamic)obj3)?.Close(false);
			}
			catch
			{
			}
			try
			{
				((dynamic)obj4)?.Close(false);
			}
			catch
			{
			}
			try
			{
				((dynamic)obj2)?.Quit();
			}
			catch
			{
			}
			ReleaseCom((object?)val);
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
		this.pnlHeader = new System.Windows.Forms.Panel();
		this.lblTitle = new System.Windows.Forms.Label();
		this.lblSubtitle = new System.Windows.Forms.Label();
		this.pnlOriginal = new System.Windows.Forms.Panel();
		this.lblOriginalIcon = new System.Windows.Forms.Label();
		this.lblOriginalText = new System.Windows.Forms.Label();
		this.pnlRevised = new System.Windows.Forms.Panel();
		this.lblRevisedIcon = new System.Windows.Forms.Label();
		this.lblRevisedText = new System.Windows.Forms.Label();
		this.lblArrow = new System.Windows.Forms.Label();
		this.btnSelect = new System.Windows.Forms.Button();
		this.btnReset = new System.Windows.Forms.Button();
		this.lblStatus = new System.Windows.Forms.Label();
		this.pnlHeader.SuspendLayout();
		this.pnlOriginal.SuspendLayout();
		this.pnlRevised.SuspendLayout();
		base.SuspendLayout();
		this.pnlHeader.BackColor = System.Drawing.Color.FromArgb(30, 80, 150);
		this.pnlHeader.Controls.Add(this.lblTitle);
		this.pnlHeader.Controls.Add(this.lblSubtitle);
		this.pnlHeader.Dock = System.Windows.Forms.DockStyle.Top;
		this.pnlHeader.Location = new System.Drawing.Point(0, 0);
		this.pnlHeader.Name = "pnlHeader";
		this.pnlHeader.Size = new System.Drawing.Size(800, 76);
		this.pnlHeader.TabIndex = 0;
		this.lblTitle.AutoSize = true;
		this.lblTitle.Font = new System.Drawing.Font("Segoe UI", 16f, System.Drawing.FontStyle.Bold);
		this.lblTitle.ForeColor = System.Drawing.Color.White;
		this.lblTitle.Location = new System.Drawing.Point(28, 12);
		this.lblTitle.Name = "lblTitle";
		this.lblTitle.Size = new System.Drawing.Size(216, 37);
		this.lblTitle.TabIndex = 0;
		this.lblTitle.Text = "DOCX Compare";
		this.lblSubtitle.AutoSize = true;
		this.lblSubtitle.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.lblSubtitle.ForeColor = System.Drawing.Color.FromArgb(190, 215, 255);
		this.lblSubtitle.Location = new System.Drawing.Point(30, 48);
		this.lblSubtitle.Name = "lblSubtitle";
		this.lblSubtitle.Size = new System.Drawing.Size(339, 20);
		this.lblSubtitle.TabIndex = 1;
		this.lblSubtitle.Text = "두 Word 문서의 변경 내용을 자동으로 비교합니다";
		this.pnlOriginal.BackColor = System.Drawing.Color.White;
		this.pnlOriginal.Controls.Add(this.lblOriginalIcon);
		this.pnlOriginal.Controls.Add(this.lblOriginalText);
		this.pnlOriginal.Location = new System.Drawing.Point(44, 108);
		this.pnlOriginal.Name = "pnlOriginal";
		this.pnlOriginal.Size = new System.Drawing.Size(310, 200);
		this.pnlOriginal.TabIndex = 1;
		this.lblOriginalIcon.BackColor = System.Drawing.Color.Transparent;
		this.lblOriginalIcon.Font = new System.Drawing.Font("Segoe UI Emoji", 30f);
		this.lblOriginalIcon.Location = new System.Drawing.Point(0, 38);
		this.lblOriginalIcon.Name = "lblOriginalIcon";
		this.lblOriginalIcon.Size = new System.Drawing.Size(310, 68);
		this.lblOriginalIcon.TabIndex = 0;
		this.lblOriginalIcon.Text = "\ud83d\udcc4";
		this.lblOriginalIcon.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.lblOriginalText.BackColor = System.Drawing.Color.Transparent;
		this.lblOriginalText.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.lblOriginalText.ForeColor = System.Drawing.Color.FromArgb(100, 120, 150);
		this.lblOriginalText.Location = new System.Drawing.Point(0, 112);
		this.lblOriginalText.Name = "lblOriginalText";
		this.lblOriginalText.Size = new System.Drawing.Size(310, 68);
		this.lblOriginalText.TabIndex = 1;
		this.lblOriginalText.Text = "원본 파일을 여기에 드롭\n(.docx)";
		this.lblOriginalText.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.pnlRevised.BackColor = System.Drawing.Color.White;
		this.pnlRevised.Controls.Add(this.lblRevisedIcon);
		this.pnlRevised.Controls.Add(this.lblRevisedText);
		this.pnlRevised.Location = new System.Drawing.Point(446, 108);
		this.pnlRevised.Name = "pnlRevised";
		this.pnlRevised.Size = new System.Drawing.Size(310, 200);
		this.pnlRevised.TabIndex = 3;
		this.lblRevisedIcon.BackColor = System.Drawing.Color.Transparent;
		this.lblRevisedIcon.Font = new System.Drawing.Font("Segoe UI Emoji", 30f);
		this.lblRevisedIcon.Location = new System.Drawing.Point(0, 38);
		this.lblRevisedIcon.Name = "lblRevisedIcon";
		this.lblRevisedIcon.Size = new System.Drawing.Size(310, 68);
		this.lblRevisedIcon.TabIndex = 0;
		this.lblRevisedIcon.Text = "\ud83d\udcdd";
		this.lblRevisedIcon.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.lblRevisedText.BackColor = System.Drawing.Color.Transparent;
		this.lblRevisedText.Font = new System.Drawing.Font("Segoe UI", 10f);
		this.lblRevisedText.ForeColor = System.Drawing.Color.FromArgb(100, 120, 150);
		this.lblRevisedText.Location = new System.Drawing.Point(0, 112);
		this.lblRevisedText.Name = "lblRevisedText";
		this.lblRevisedText.Size = new System.Drawing.Size(310, 68);
		this.lblRevisedText.TabIndex = 1;
		this.lblRevisedText.Text = "수정본 파일을 여기에 드롭\n(.docx)";
		this.lblRevisedText.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.lblArrow.Font = new System.Drawing.Font("Segoe UI", 22f, System.Drawing.FontStyle.Bold);
		this.lblArrow.ForeColor = System.Drawing.Color.FromArgb(180, 200, 230);
		this.lblArrow.Location = new System.Drawing.Point(370, 108);
		this.lblArrow.Name = "lblArrow";
		this.lblArrow.Size = new System.Drawing.Size(60, 200);
		this.lblArrow.TabIndex = 2;
		this.lblArrow.Text = "→";
		this.lblArrow.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		this.btnSelect.BackColor = System.Drawing.Color.FromArgb(160, 185, 220);
		this.btnSelect.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnSelect.Enabled = false;
		this.btnSelect.FlatAppearance.BorderSize = 0;
		this.btnSelect.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnSelect.Font = new System.Drawing.Font("Segoe UI", 10.5f, System.Drawing.FontStyle.Bold);
		this.btnSelect.ForeColor = System.Drawing.Color.White;
		this.btnSelect.Location = new System.Drawing.Point(122, 340);
		this.btnSelect.Name = "btnSelect";
		this.btnSelect.Size = new System.Drawing.Size(154, 44);
		this.btnSelect.TabIndex = 4;
		this.btnSelect.Text = "비교 실행";
		this.btnSelect.UseVisualStyleBackColor = false;
		this.btnReset.BackColor = System.Drawing.Color.White;
		this.btnReset.Cursor = System.Windows.Forms.Cursors.Hand;
		this.btnReset.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(30, 80, 150);
		this.btnReset.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
		this.btnReset.Font = new System.Drawing.Font("Segoe UI", 10.5f);
		this.btnReset.ForeColor = System.Drawing.Color.FromArgb(30, 80, 150);
		this.btnReset.Location = new System.Drawing.Point(524, 340);
		this.btnReset.Name = "btnReset";
		this.btnReset.Size = new System.Drawing.Size(154, 44);
		this.btnReset.TabIndex = 5;
		this.btnReset.Text = "초기화";
		this.btnReset.UseVisualStyleBackColor = false;
		this.lblStatus.Font = new System.Drawing.Font("Segoe UI", 9f);
		this.lblStatus.ForeColor = System.Drawing.Color.FromArgb(80, 100, 130);
		this.lblStatus.Location = new System.Drawing.Point(44, 402);
		this.lblStatus.Name = "lblStatus";
		this.lblStatus.Size = new System.Drawing.Size(712, 28);
		this.lblStatus.TabIndex = 6;
		this.lblStatus.Text = "원본/수정본 파일을 드롭하세요.";
		this.lblStatus.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
		base.AutoScaleDimensions = new System.Drawing.SizeF(9f, 21f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
		this.BackColor = System.Drawing.Color.FromArgb(240, 244, 248);
		base.ClientSize = new System.Drawing.Size(800, 448);
		base.Controls.Add(this.pnlHeader);
		base.Controls.Add(this.pnlOriginal);
		base.Controls.Add(this.lblArrow);
		base.Controls.Add(this.pnlRevised);
		base.Controls.Add(this.btnSelect);
		base.Controls.Add(this.btnReset);
		base.Controls.Add(this.lblStatus);
		this.Font = new System.Drawing.Font("Segoe UI", 9.5f);
		base.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
		base.MaximizeBox = false;
		base.Name = "Form1";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
		this.Text = "DOCX Compare";
		this.pnlHeader.ResumeLayout(false);
		this.pnlHeader.PerformLayout();
		this.pnlOriginal.ResumeLayout(false);
		this.pnlRevised.ResumeLayout(false);
		base.ResumeLayout(false);
	}
}
