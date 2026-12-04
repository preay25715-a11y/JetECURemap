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
        AddHandler btnUpdDo.Click, AddressOf OnUpdateDo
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
    Private Sub ShowChangelog()
        Dim txt As String
        Try
            txt = File.ReadAllText(Path.Combine(Application.StartupPath, "CHANGELOG_TH.md"), Encoding.UTF8)
        Catch
            txt = "ไม่พบไฟล์ CHANGELOG_TH.md ข้างตัวโปรแกรม"
        End Try
        txt = txt.Replace(vbCrLf, vbLf).Replace(vbLf, vbCrLf)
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

    ' ปุ่มอัปเดตที่แถบบน: มีเวอร์ชันใหม่ = เริ่มอัปเดต / นอกนั้น = เช็คเวอร์ชันให้เลย
    Private Async Sub OnHeaderUpdateClick(sender As Object, e As EventArgs)
        If updCts IsNot Nothing OrElse updInfo IsNot Nothing Then
            OnUpdateDo(sender, e)
            Return
        End If
        btnHdrUpd.Text = "กำลังเช็ค..."
        btnHdrUpd.Invalidate()
        Await CheckUpdate(False)
        UpdateHeaderBadge()
        If updInfo IsNot Nothing Then
            OnUpdateDo(sender, e)
        Else
            MessageBox.Show(Me, lblUpdState.Text, "อัปเดตโปรแกรม")
        End If
    End Sub

    Private Sub SetUpd(txt As String, c As Color)
        lblUpdState.Text = txt
        lblUpdState.ForeColor = c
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
                SetUpd($"มีเวอร์ชันใหม่ v{info.VersionText} — กด 'อัปเดตเดี๋ยวนี้'{n}", Theme.Good)
                Log("พบเวอร์ชันใหม่ v" & info.VersionText & " (ตั้งค่า → อัปเดตโปรแกรม)")
                If silent AndAlso Not busy Then SetState("มีเวอร์ชันใหม่ v" & info.VersionText & " — ไปที่ ตั้งค่า → อัปเดตโปรแกรม", Theme.Warn)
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
        End Try
    End Function

    Private Sub OnUpdProgress(done As Long, total As Long)
        Dim pct As Integer = -1
        If total > 0 Then pct = CInt(done * 100L \ total)
        Dim key As Integer = If(pct >= 0, pct, CInt(done \ 1048576L))
        If key = updLastPct Then Return
        updLastPct = key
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
            MessageBox.Show(Me, "กำลังทำงานกับ ECU อยู่ (อ่าน/ดูด/อัด) — ห้ามอัปเดตตอนนี้ รอให้งานเสร็จก่อนแล้วกดใหม่", "อัปเดตโปรแกรม")
            Return
        End If
        Dim info = updInfo
        Dim ask = $"อัปเดตเป็นเวอร์ชัน v{info.VersionText} ไหม?" & vbCrLf & vbCrLf &
                  "โปรแกรมจะดาวน์โหลดตัวติดตั้ง ปิดตัวเอง แล้วติดตั้งทับให้อัตโนมัติ" & vbCrLf &
                  "ไฟล์ในคลัง การตั้งค่า และ License จะไม่หาย" & vbCrLf &
                  If(String.IsNullOrWhiteSpace(info.Notes), "", vbCrLf & "มีอะไรใหม่:" & vbCrLf & info.Notes.Trim())
        If MessageBox.Show(Me, ask, "อัปเดตโปรแกรม", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return

        Dim cts As New CancellationTokenSource(TimeSpan.FromMinutes(30))
        updCts = cts
        updLastPct = -2
        btnUpdDo.Text = "ยกเลิกดาวน์โหลด"
        btnUpdCheck.Enabled = False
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
