' ============================================================================
'  MainForm.Update.vb  -  ปุ่ม "เช็คเวอร์ชัน / อัปเดตเดี๋ยวนี้" (หน้า ตั้งค่า → อัปเดตโปรแกรม)
'
'  ขั้นตอนฝั่งลูกค้า: เช็คเวอร์ชัน (Release ล่าสุดบน GitHub ของร้าน) -> เจอตัวใหม่ -> กดอัปเดต
'                      -> โหลดตัวติดตั้ง + ตรวจ SHA-256 -> ปิดโปรแกรม -> ติดตั้งทับในโฟลเดอร์เดิม -> เปิดโปรแกรมให้ใหม่
'  ไฟล์ในคลัง (Library), settings.ini, ecudb.csv, License ไม่ถูกแตะ
'  ฝั่งร้านปล่อยเวอร์ชัน: แก้เลข Version -> push ขึ้น GitHub -> Actions ออก Release ให้เอง (ดู UPDATE_GUIDE_TH.md)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    ' ปุ่มที่แถบบนสุด: แสดงเลขเวอร์ชัน / กดเช็คเวอร์ชัน / กลายเป็น "⬆ อัปเดต vX" (สีเขียว) เมื่อมีเวอร์ชันใหม่
    Private btnHdrUpd As New NeonButton With {.Text = "⟳ อัปเดต", .Width = 150, .Height = 46}
    Private lblUpdCur As New Label With {.AutoSize = True, .Font = Theme.NumFont(13), .ForeColor = Theme.Accent2, .Margin = New Padding(4, 12, 4, 0)}
    Private btnUpdCheck As New NeonButton With {.Text = "เช็คเวอร์ชัน", .Width = 150, .Height = 42}
    Private btnUpdLog As New NeonButton With {.Text = "ประวัติเวอร์ชัน", .Width = 150, .Height = 36}
    Private btnUpdDo As New NeonButton With {.Text = "อัปเดตเดี๋ยวนี้", .Width = 180, .Height = 42, .Glow = Theme.Good, .Enabled = False}
    Private lblUpdState As New Label With {.AutoSize = True, .MaximumSize = New Size(360, 0), .ForeColor = Theme.DimC,
                                           .Text = "ยังไม่ได้เช็ค", .Margin = New Padding(4, 12, 4, 0)}
    Private chkUpdAuto As New CheckBox With {.Text = "เช็คอัตโนมัติตอนเปิดโปรแกรม", .Checked = True, .ForeColor = Theme.TextC,
                                             .AutoSize = True, .Margin = New Padding(4, 10, 4, 0)}
    Private updInfo As UpdateInfo = Nothing
    Private updChecking As Boolean = False
    Private updCts As CancellationTokenSource = Nothing
    Private updLastPct As Integer = -2

    Private Function BuildUpdateFrame() As NeonFrame
        Dim f As New NeonFrame With {.Title = "อัปเดตโปรแกรม", .Dock = DockStyle.Fill}
        f.Controls.Add(FormTable(New Object()() {
            New Object() {"เวอร์ชันที่ใช้อยู่", Row(lblUpdCur, btnUpdLog)},
            New Object() {"", Row(btnUpdCheck, btnUpdDo)},
            New Object() {"สถานะ", lblUpdState},
            New Object() {"", chkUpdAuto}}))
        AddHandler btnUpdCheck.Click, Async Sub() Await CheckUpdate(False)
        AddHandler btnUpdDo.Click, Sub() ShowUpdateWindow()
        AddHandler btnUpdLog.Click, Sub() ShowChangelog()
        Return f
    End Function

    ' เรียกครั้งเดียวตอนเปิดโปรแกรม (หลัง LoadSettings): ใส่เลขเวอร์ชัน + เช็คอัตโนมัติหลังเปิด ~7 วินาที
    Private Sub InitUpdate()
        Dim v = UpdateService.CurrentVersion.ToString()
        lblUpdCur.Text = "v" & v
        Text = "Jet ECU Remap HONDA K-line  v" & v
        UpdateHeaderBadge()
        Log("Jet ECU Remap v" & v)
        Dim tm As New System.Windows.Forms.Timer With {.Interval = 7000}
        AddHandler tm.Tick, Async Sub()
                                tm.Stop()
                                If chkUpdAuto.Checked AndAlso Not busy Then
                                    Await CheckUpdate(True)
                                End If
                            End Sub
        tm.Start()
    End Sub

    ' ตอนนี้ทำงานกับ ECU อยู่ไหม (ห้ามอัปเดต) — การค้นหา ECU เงียบๆ ที่โปรแกรมทำเองทุก 2.5 วินาทีไม่นับ
    Private Function EcuBusyForUpdate() As Boolean
        Return busy OrElse (connecting AndAlso Not quietProbe)
    End Function

    ' ตัดข้อความเหลือ n บรรทัดแรก (ใช้โชว์หมายเหตุเวอร์ชันในกรอบสถานะ)
    Private Shared Function FirstLines(txt As String, n As Integer) As String
        Dim lines = txt.Replace(vbCrLf, vbLf).Split(New Char() {ChrW(10)}, StringSplitOptions.RemoveEmptyEntries)
        If lines.Length <= n Then Return String.Join(vbCrLf, lines).Trim()
        Return String.Join(vbCrLf, lines.Take(n)).Trim() & vbCrLf & "…"
    End Function

    ' แสดงไฟล์ CHANGELOG_TH.md (ประวัติการแก้ไขแต่ละเวอร์ชัน)
    Private Shared Function ReadChangelogText() As String
        Dim txt As String
        Try
            txt = File.ReadAllText(Path.Combine(Application.StartupPath, "CHANGELOG_TH.md"), Encoding.UTF8)
        Catch
            txt = "ไม่พบไฟล์ CHANGELOG_TH.md ข้างตัวโปรแกรม"
        End Try
        Return txt.Replace(vbCrLf, vbLf).Replace(vbLf, vbCrLf)
    End Function

    Private Sub ShowChangelog()
        Dim txt = ReadChangelogText()
        Using f As New Form With {.Text = "ประวัติการแก้ไข — v" & UpdateService.CurrentVersion.ToString(), .Width = 780, .Height = 620,
                                  .StartPosition = FormStartPosition.CenterParent, .BackColor = Theme.Bg, .ForeColor = Theme.TextC,
                                  .Padding = New Padding(12)}
            Dim t As New TextBox With {.Multiline = True, .ReadOnly = True, .Dock = DockStyle.Fill, .ScrollBars = ScrollBars.Vertical,
                                       .BackColor = Theme.PanelC, .ForeColor = Theme.TextC, .Font = Theme.UiFont(11),
                                       .BorderStyle = BorderStyle.None, .Text = txt}
            f.Controls.Add(t)
            AddHandler f.Shown, Sub() t.Select(0, 0)
            f.ShowDialog(Me)
        End Using
    End Sub

    ' ป้ายปุ่มอัปเดตที่แถบบน: เวอร์ชันปัจจุบัน หรือเวอร์ชันใหม่ที่พบ
    Private Sub UpdateHeaderBadge()
        If updInfo IsNot Nothing Then
            btnHdrUpd.Text = "⬆ อัปเดต v" & updInfo.VersionText
            btnHdrUpd.Glow = Theme.Good
            btnHdrUpd.Selected = True
        Else
            btnHdrUpd.Text = "⟳ v" & UpdateService.CurrentVersion.ToString()
            btnHdrUpd.Glow = Color.Empty
            btnHdrUpd.Selected = False
        End If
        btnHdrUpd.Invalidate()
    End Sub

    ' ปุ่มอัปเดตที่แถบบน: เปิดหน้าต่างอัปเดต (เช็คเวอร์ชันให้เองตอนเปิด)
    Private Sub OnHeaderUpdateClick(sender As Object, e As EventArgs)
        ShowUpdateWindow()
    End Sub

    ' ------------------------------------------------------------ หน้าต่างอัปเดต (ธีมเดียวกับโปรแกรม)
    Private updWin As Form = Nothing
    Private uwVer As Label
    Private uwState As Label
    Private uwNotesHdr As Label
    Private uwNotes As TextBox
    Private uwBar As NeonProgress
    Private uwDo As NeonButton
    Private uwCheck As NeonButton

    Private Function WinAlive() As Boolean
        Return updWin IsNot Nothing AndAlso Not updWin.IsDisposed
    End Function

    Private Sub ShowUpdateWindow()
        If WinAlive() Then
            updWin.Activate()
            Return
        End If
        Using f As New Form With {.Text = "อัปเดตโปรแกรม", .ClientSize = New Size(640, 600), .FormBorderStyle = FormBorderStyle.FixedDialog,
                                  .MaximizeBox = False, .MinimizeBox = False, .ShowInTaskbar = False, .StartPosition = FormStartPosition.CenterParent,
                                  .BackColor = Theme.Outer, .ForeColor = Theme.TextC, .Padding = New Padding(12)}
            Dim card As New NeonFrame With {.Title = "⟳  อัปเดตโปรแกรม", .Dock = DockStyle.Fill, .Padding = New Padding(22, 46, 22, 14)}
            Dim tl As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 1, .RowCount = 6, .BackColor = Theme.PanelC}
            tl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
            tl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tl.RowStyles.Add(New RowStyle(SizeType.Percent, 100))
            tl.RowStyles.Add(New RowStyle(SizeType.Absolute, 40))
            tl.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            uwVer = New Label With {.AutoSize = True, .Font = Theme.UiFont(13, True), .ForeColor = Theme.Accent2, .BackColor = Theme.PanelC,
                                    .Margin = New Padding(0, 2, 0, 6)}
            uwState = New Label With {.AutoSize = True, .MaximumSize = New Size(570, 0), .Font = Theme.UiFont(11, True), .BackColor = Theme.PanelC,
                                      .ForeColor = lblUpdState.ForeColor, .Text = FirstLine(lblUpdState.Text), .Margin = New Padding(0, 2, 0, 8)}
            uwNotesHdr = New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .BackColor = Theme.PanelC, .Margin = New Padding(0, 4, 0, 2)}
            uwNotes = New TextBox With {.Multiline = True, .ReadOnly = True, .Dock = DockStyle.Fill, .ScrollBars = ScrollBars.Vertical,
                                        .BackColor = Theme.InputBg, .ForeColor = Theme.TextC, .Font = Theme.UiFont(10.5F),
                                        .BorderStyle = BorderStyle.None, .Margin = New Padding(0, 2, 0, 6)}
            uwBar = New NeonProgress With {.Dock = DockStyle.Fill, .Visible = False, .Text = ""}
            uwDo = New NeonButton With {.Text = "⬇  อัปเดตเดี๋ยวนี้", .Width = 250, .Height = 58, .Primary = True, .Enabled = False}
            uwCheck = New NeonButton With {.Text = "เช็คอีกครั้ง", .Width = 150, .Height = 58}
            Dim closeB As New NeonButton With {.Text = "ปิด", .Width = 110, .Height = 58}
            Dim btns As New FlowLayoutPanel With {.AutoSize = True, .WrapContents = False, .BackColor = Theme.PanelC, .Margin = New Padding(0)}
            btns.Controls.AddRange(New Control() {uwDo, uwCheck, closeB})

            tl.Controls.Add(uwVer, 0, 0)
            tl.Controls.Add(uwState, 0, 1)
            tl.Controls.Add(uwNotesHdr, 0, 2)
            tl.Controls.Add(uwNotes, 0, 3)
            tl.Controls.Add(uwBar, 0, 4)
            tl.Controls.Add(btns, 0, 5)
            card.Controls.Add(tl)
            f.Controls.Add(card)

            AddHandler uwDo.Click, AddressOf OnUpdateDo
            AddHandler uwCheck.Click, Async Sub() Await CheckUpdate(False)
            AddHandler closeB.Click, Sub() f.Close()
            AddHandler f.FormClosing, Sub(s2, e2) If updCts IsNot Nothing Then updCts.Cancel()
            AddHandler f.Shown, Async Sub()
                                    If updInfo Is Nothing AndAlso Not updChecking AndAlso updCts Is Nothing Then
                                        Await CheckUpdate(False)
                                    End If
                                End Sub
            updWin = f
            RefreshUpdateWindow()
            Try
                f.ShowDialog(Me)
            Finally
                updWin = Nothing
            End Try
        End Using
    End Sub

    ' ข้อความบรรทัดแรก (ในหน้าต่างอัปเดตแสดงหมายเหตุแยกกล่องต่างหาก)
    Private Shared Function FirstLine(t As String) As String
        If t Is Nothing Then Return ""
        Return t.Replace(vbCrLf, vbLf).Split(New Char() {ChrW(10)})(0)
    End Function

    ' อัปเดตหน้าตาหน้าต่างให้ตรงกับสถานะ (เวอร์ชันใหม่ / หมายเหตุ / ปุ่ม)
    Private Sub RefreshUpdateWindow()
        If Not WinAlive() Then Return
        Dim cur = "v" & UpdateService.CurrentVersion.ToString()
        If updInfo IsNot Nothing Then
            uwVer.Text = $"ใช้อยู่ {cur}   →   ล่าสุด v{updInfo.VersionText}"
            uwNotesHdr.Text = $"มีอะไรใหม่ใน v{updInfo.VersionText}"
            Dim n = If(String.IsNullOrWhiteSpace(updInfo.Notes), "(ไม่มีหมายเหตุ)", updInfo.Notes.Trim())
            uwNotes.Text = n.Replace("**", "").Replace("`", "").Replace(vbCrLf, vbLf).Replace(vbLf, vbCrLf)
        Else
            uwVer.Text = $"ใช้อยู่ {cur}"
            uwNotesHdr.Text = "ประวัติการแก้ไข"
            uwNotes.Text = ReadChangelogText().Replace("**", "").Replace("`", "")
        End If
        uwNotes.Select(0, 0)
        Dim downloading = (updCts IsNot Nothing)
        uwDo.Text = If(downloading, "ยกเลิกดาวน์โหลด", "⬇  อัปเดตเดี๋ยวนี้")
        uwDo.Enabled = downloading OrElse (updInfo IsNot Nothing AndAlso Not updChecking)
        uwCheck.Enabled = Not updChecking AndAlso Not downloading
        uwBar.Visible = downloading
        uwDo.Invalidate() : uwCheck.Invalidate()
    End Sub

    Private Sub SetUpd(txt As String, c As Color)
        lblUpdState.Text = txt
        lblUpdState.ForeColor = c
        If WinAlive() Then
            uwState.Text = FirstLine(txt)
            uwState.ForeColor = c
        End If
    End Sub

    ' silent = เช็คเงียบตอนเปิดโปรแกรม (ไม่ขึ้น error ที่หน้าจอ แค่เขียน Log)
    Private Async Function CheckUpdate(silent As Boolean) As Task
        If updChecking OrElse updCts IsNot Nothing Then Return
        updChecking = True
        btnUpdCheck.Enabled = False
        If Not silent Then SetUpd("กำลังเช็คเวอร์ชัน...", Theme.Accent2)
        Try
            Dim info As UpdateInfo
            Using cts As New CancellationTokenSource(TimeSpan.FromSeconds(25))
                info = Await UpdateService.CheckAsync(cts.Token)
            End Using
            If info.Version.CompareTo(UpdateService.CurrentVersion) > 0 Then
                updInfo = info
                btnUpdDo.Enabled = True
                Dim n = If(String.IsNullOrWhiteSpace(info.Notes), "", vbCrLf & FirstLines(info.Notes, 4))
                SetUpd($"มีเวอร์ชันใหม่ v{info.VersionText} — กดอัปเดตเดี๋ยวนี้ได้เลย{n}", Theme.Good)
                Log("พบเวอร์ชันใหม่ v" & info.VersionText & " (กดปุ่มอัปเดตที่แถบบน)")
                If silent AndAlso Not busy Then SetState("มีเวอร์ชันใหม่ v" & info.VersionText & " — กดปุ่มอัปเดตที่แถบบน", Theme.Warn)
            Else
                updInfo = Nothing
                btnUpdDo.Enabled = False
                SetUpd("เป็นเวอร์ชันล่าสุดแล้ว ✔", Theme.Good)
            End If
            UpdateHeaderBadge()
        Catch ex As OperationCanceledException
            If Not silent Then SetUpd("หมดเวลา — เช็คอินเทอร์เน็ตแล้วลองใหม่", Theme.Bad)
        Catch ex As Exception
            Dim m = ex.Message
            If TypeOf ex Is System.Net.Http.HttpRequestException Then m = "ต่อ GitHub ไม่ได้ — เช็คอินเทอร์เน็ตแล้วลองใหม่ (" & ex.Message & ")"
            If silent Then
                Log("เช็คเวอร์ชันอัตโนมัติไม่สำเร็จ: " & m)
            Else
                SetUpd("เช็คเวอร์ชันไม่สำเร็จ: " & m, Theme.Bad)
            End If
        Finally
            updChecking = False
            btnUpdCheck.Enabled = True
            RefreshUpdateWindow()
        End Try
    End Function

    Private Sub OnUpdProgress(done As Long, total As Long)
        Dim pct As Integer = -1
        If total > 0 Then pct = CInt(done * 100L \ total)
        Dim key As Integer = If(pct >= 0, pct, CInt(done \ 1048576L))
        If key = updLastPct Then Return
        updLastPct = key
        If WinAlive() AndAlso pct >= 0 Then
            uwBar.Value = pct / 100.0
            uwBar.Text = pct & "%"
            uwBar.Invalidate()
        End If
        If pct >= 0 Then
            SetUpd($"กำลังดาวน์โหลด {pct}%  ({done / 1048576.0:0.0} / {total / 1048576.0:0.0} MB)", Theme.Accent2)
        Else
            SetUpd($"กำลังดาวน์โหลด {done / 1048576.0:0.0} MB", Theme.Accent2)
        End If
    End Sub

    Private Async Sub OnUpdateDo(sender As Object, e As EventArgs)
        If updCts IsNot Nothing Then          ' กำลังโหลดอยู่ = ปุ่มนี้คือ "ยกเลิก"
            updCts.Cancel()
            Return
        End If
        If updInfo Is Nothing Then Return
        If EcuBusyForUpdate() Then
            SetUpd("กำลังทำงานกับ ECU อยู่ (อ่าน/ดูด/อัด) — ห้ามอัปเดตตอนนี้ รอให้งานเสร็จก่อนแล้วกดใหม่", Theme.Warn)
            Return
        End If
        Dim info = updInfo

        Dim cts As New CancellationTokenSource(TimeSpan.FromMinutes(30))
        updCts = cts
        updLastPct = -2
        btnUpdDo.Text = "ยกเลิกดาวน์โหลด"
        btnUpdCheck.Enabled = False
        If WinAlive() Then
            uwBar.Value = 0
            uwBar.Text = "0%"
        End If
        RefreshUpdateWindow()
        Dim setupPath As String = Nothing
        Try
            SetUpd("กำลังดาวน์โหลด 0%...", Theme.Accent2)
            setupPath = Await UpdateService.DownloadAsync(info, AddressOf OnUpdProgress, cts.Token)
        Catch ex As OperationCanceledException
            SetUpd("ยกเลิกดาวน์โหลดแล้ว", Theme.Warn)
        Catch ex As Exception
            SetUpd("ดาวน์โหลดไม่สำเร็จ: " & ex.Message, Theme.Bad)
        Finally
            cts.Dispose()
            updCts = Nothing
            btnUpdDo.Text = "อัปเดตเดี๋ยวนี้"
            btnUpdCheck.Enabled = True
            RefreshUpdateWindow()
        End Try
        If setupPath Is Nothing Then Return
        If EcuBusyForUpdate() Then
            SetUpd("โหลดเสร็จแล้ว แต่ตอนนี้กำลังทำงานกับ ECU — รอให้เสร็จแล้วกด 'อัปเดตเดี๋ยวนี้' ใหม่", Theme.Warn)
            Return
        End If
        SetUpd("โหลดครบ ตรวจ SHA-256 ผ่านแล้ว — กำลังเปิดตัวติดตั้ง...", Theme.Good)
        LaunchInstaller(setupPath)
    End Sub

    ' รันโฟลเดอร์ที่ build จาก Visual Studio (bin\Debug / bin\Release) = ไม่บังคับโฟลเดอร์ติดตั้ง
    Private Shared Function IsDevFolder() As Boolean
        Dim p = Application.StartupPath.Replace("/"c, "\"c).ToLowerInvariant()
        Return Debugger.IsAttached OrElse p.Contains("\bin\debug") OrElse p.Contains("\bin\release")
    End Function

    Private Sub LaunchInstaller(setupPath As String)
        Try
            Dim args = "/SILENT /SUPPRESSMSGBOXES /NOCANCEL /NORESTART"
            If Not IsDevFolder() Then args &= " /DIR=""" & Application.StartupPath.TrimEnd("\"c) & """"
            Log("เริ่มติดตั้งเวอร์ชันใหม่ — โปรแกรมจะปิดตัวเองเพื่ออัปเดต")
            Dim psi As New ProcessStartInfo(setupPath, args) With {.UseShellExecute = True}
            Process.Start(psi)
            Application.Exit()
        Catch ex As Exception
            SetUpd("เปิดตัวติดตั้งไม่ได้: " & ex.Message & vbCrLf & "ไฟล์อยู่ที่ " & setupPath, Theme.Bad)
        End Try
    End Sub
End Class
