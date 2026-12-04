' ============================================================================
'  Splash.vb  -  หน้าโหลดเข้าโปรแกรม (โลโก้) + จุดเริ่มโปรแกรม + โหลดรูปโลโก้
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

Public Module Program
    Private Sub ReportCrash(ex As Exception)
        Dim msg = ex.ToString()
        Try
            File.WriteAllText(Path.Combine(AppContext.BaseDirectory, "crash.log"), DateTime.Now.ToString("u") & vbCrLf & msg)
        Catch
        End Try
        MessageBox.Show("โปรแกรมเกิดข้อผิดพลาด (บันทึกไว้ที่ crash.log)" & vbCrLf & vbCrLf & msg, "Jet ECU Remap", MessageBoxButtons.OK, MessageBoxIcon.Error)
    End Sub

    <STAThread>
    Public Sub Main()
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException)
        AddHandler Application.ThreadException, Sub(s, e) ReportCrash(e.Exception)
        AddHandler AppDomain.CurrentDomain.UnhandledException, Sub(s, e) ReportCrash(CType(e.ExceptionObject, Exception))

        Dim splash As SplashForm = Nothing
        Try
            splash = New SplashForm()
            splash.Show()
            Application.DoEvents()

            Dim steps = New String() {"กำลังเตรียมระบบ...", "โหลดธีมและโลโก้...", "ตรวจหาพอร์ต K-line...", "เตรียมคลังไฟล์ ECU..."}
            For i = 0 To steps.Length - 1
                splash.SetProgress((i + 1) / 6.0, steps(i))
                For k = 1 To 8
                    System.Threading.Thread.Sleep(30)
                    Application.DoEvents()
                Next
            Next

            splash.SetProgress(0.85, "สร้างหน้าจอหลัก...")
            Dim main As New MainForm()
            splash.SetProgress(1.0, "พร้อมใช้งาน")
            For k = 1 To 12
                System.Threading.Thread.Sleep(30)
                Application.DoEvents()
            Next
            splash.Close()
            splash.Dispose()
            splash = Nothing

            ' ต้องมี License ที่ใช้ได้ก่อนเข้าโปรแกรม
            Dim li = LicenseManager.Load()
            If Not li.Valid Then
                Using d As New LicenseDialog(li)
                    d.Text = "ต้องเปิดใช้งาน License ก่อนใช้โปรแกรม — Jet ECU Remap"
                    d.ShowDialog()
                    li = d.Result
                End Using
                If li Is Nothing OrElse Not li.Valid Then Return
            End If
            Application.Run(main)
        Catch ex As Exception
            Try
                If splash IsNot Nothing Then splash.Close()
            Catch
            End Try
            ReportCrash(ex)
        End Try
    End Sub
End Module

Public Module AppAssets
    Public ReadOnly Property DefaultLogoPath As String
        Get
            Return Path.Combine(Application.StartupPath, "logo.png")
        End Get
    End Property

    Public ReadOnly Property CustomLogoPath As String
        Get
            Return Path.Combine(Application.StartupPath, "custom_logo.png")
        End Get
    End Property

    ' ไอคอนหน้าต่างจากโลโก้ (สำรอง กรณีดึงไอคอนจากตัว .exe ไม่ได้)
    Public Function LogoIcon() As System.Drawing.Icon
        Try
            Using img = LoadLogo()
                If img Is Nothing Then Return Nothing
                Using bmp As New Bitmap(img, New Size(48, 48))
                    Return System.Drawing.Icon.FromHandle(bmp.GetHicon())
                End Using
            End Using
        Catch
            Return Nothing
        End Try
    End Function

    ' โหลดรูปโดยไม่ล็อกไฟล์ (custom_logo.png ก่อน ถ้าไม่มีใช้ logo.png)
    Public Function LoadLogo() As Image
        For Each p In New String() {CustomLogoPath, DefaultLogoPath}
            Try
                If File.Exists(p) Then
                    Using fs As New FileStream(p, FileMode.Open, FileAccess.Read)
                        Using img = Image.FromStream(fs)
                            Return New Bitmap(img)
                        End Using
                    End Using
                End If
            Catch
            End Try
        Next
        Return Nothing
    End Function
End Module

Public Class SplashForm
    Inherits Form

    Private logo As Image
    Private progress As Double
    Private status As String = "กำลังโหลด..."

    Public Sub New()
        FormBorderStyle = FormBorderStyle.None
        StartPosition = FormStartPosition.CenterScreen
        ClientSize = New Size(560, 640)
        BackColor = Color.FromArgb(4, 7, 14)
        DoubleBuffered = True
        ShowInTaskbar = False
        TopMost = True
        logo = AppAssets.LoadLogo()
        Try
            Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath)
        Catch
        End Try
    End Sub

    Public Sub SetProgress(p As Double, msg As String)
        progress = Math.Max(0, Math.Min(1, p))
        status = msg
        Invalidate()
        Update()
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.InterpolationMode = InterpolationMode.HighQualityBicubic
        Dim W = ClientSize.Width, H = ClientSize.Height

        ' พื้นหลังแสงน้ำเงินตรงกลาง
        Using path As New GraphicsPath()
            path.AddEllipse(-60, -40, W + 120, H - 60)
            Using br As New PathGradientBrush(path) With {.CenterColor = Color.FromArgb(18, 40, 90), .SurroundColors = {BackColor}}
                g.FillPath(br, path)
            End Using
        End Using
        ' เส้นเฉียงตกแต่ง
        Using pen As New Pen(Color.FromArgb(22, Theme.Accent), 14)
            For i = -4 To 8
                g.DrawLine(pen, i * 110, H, i * 110 + 400, 0)
            Next
        End Using
        ' กรอบเรืองแสง
        Theme.DrawGlowBorder(g, New RectangleF(6, 6, W - 13, H - 13), 18, Theme.Accent)

        ' โลโก้
        Dim ls = 380
        Dim lr As New Rectangle((W - ls) \ 2, 34, ls, ls)
        If logo IsNot Nothing Then
            g.DrawImage(logo, lr)
        Else
            Using f = Theme.NumFont(40), b As New SolidBrush(Theme.Accent2)
                TextRenderer.DrawText(g, "JET", f, lr, Theme.Accent2, TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
            End Using
        End If

        ' ชื่อโปรแกรม
        Using f = Theme.NumFont(30), path As New GraphicsPath()
            Dim title = "Jet ECU Remap"
            Dim sz = g.MeasureString(title, f)
            path.AddString(title, f.FontFamily, CInt(FontStyle.Regular), 40, New PointF((W - sz.Width * 1.05F) / 2, 425), StringFormat.GenericDefault)
            Using glow As New Pen(Color.FromArgb(70, Theme.Accent), 7)
                g.DrawPath(glow, path)
            End Using
            Using br As New LinearGradientBrush(New Rectangle(0, 420, W, 60), Theme.Accent, Theme.Accent2, 0.0F)
                g.FillPath(br, path)
            End Using
        End Using

        ' แถบโหลด
        Dim pr As New RectangleF(60, 548, W - 120, 14)
        Using b As New SolidBrush(Color.FromArgb(20, 30, 52))
            Using p = Theme.RoundRect(pr, 7)
                g.FillPath(b, p)
            End Using
        End Using
        If progress > 0 Then
            Dim fr As New RectangleF(pr.X, pr.Y, CSng(Math.Max(14, pr.Width * progress)), pr.Height)
            Using b As New LinearGradientBrush(fr, Theme.Accent, Theme.Accent2, 0.0F)
                Using p = Theme.RoundRect(fr, 7)
                    g.FillPath(b, p)
                End Using
            End Using
        End If
        TextRenderer.DrawText(g, $"{status}   {progress * 100:0}%", Theme.UiFont(10), New Rectangle(0, 572, W, 24), Theme.DimC, TextFormatFlags.HorizontalCenter)
        TextRenderer.DrawText(g, "v" & UpdateService.CurrentVersion.ToString() & "  •  Keihin K-line ECU  •  110-350cc", Theme.UiFont(9), New Rectangle(0, H - 34, W, 20),
                              Color.FromArgb(70, 90, 120), TextFormatFlags.HorizontalCenter)
    End Sub
End Class
