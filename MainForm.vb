' ============================================================================
'  MainForm.vb  -  Jet ECU Remap (PC)
'  ส่วนหลัก: แถบหัว, สลับหน้า, เชื่อมต่อ/ค่าสด, Wideband AFR, ตั้งค่า
'  ส่วนอื่นอยู่ใน MainForm.Dash.vb / MainForm.Tune.vb / MainForm.Read/Write/Tools/Common.vb
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.IO.Ports
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Drawing.Drawing2D

' ชื่อโปรแกรมแบบไล่สี
Public Class TitleLabel
    Inherits DbControl
    Public Sub New()
        Size = New Size(236, 54)
        Margin = New Padding(0, 6, 0, 0)
    End Sub
    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Under(Me))
        Using f = Theme.NumFont(18), b As New SolidBrush(Theme.Accent2)
            g.DrawString("Jet ECU Remap", f, b, 0, 2)
        End Using
        TextRenderer.DrawText(g, "v" & UpdateService.CurrentVersion.ToString(), Theme.UiFont(8, True), New Point(1, 33), Theme.Accent2)
    End Sub
End Class

' กรอบการ์ดมีหัวข้อ (ใส่คอนโทรลข้างในได้) — ขอบเส้นเรียบมุมมนแบบแอป
Public Class NeonFrame
    Inherits Panel
    Public Property Title As String = ""
    Public Property Glow As Color = Color.Empty
    Public Sub New()
        DoubleBuffered = True
        ResizeRedraw = True
        BackColor = Theme.Bg
        Padding = New Padding(18, 50, 18, 16)
        Margin = New Padding(8)
    End Sub
    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim r As New RectangleF(4, 4, Width - 9, Height - 9)
        Using b As New SolidBrush(Theme.PanelC)
            Using p = Theme.RoundRect(r, 20)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 20, If(Glow.IsEmpty, Theme.LineC, Theme.Mix(Theme.LineC, Glow, 0.8)))
        If Title <> "" Then
            TextRenderer.DrawText(g, Title, Theme.UiFont(14, True), New Point(20, 16), Theme.TextC)
        End If
    End Sub
End Class

Partial Public Class MainForm
    Inherits Form

    ' ===================================================================== state
    Private ecu As New HondaKLine()
    Private live As New LiveData()
    Private liveCts As CancellationTokenSource
    Private liveTask As Task
    Private opCts As CancellationTokenSource
    Private ReadOnly demoOn As Boolean = False   ' ถอดโหมด DEMO แล้ว (คงเป็น False เสมอ)
    Private connected As Boolean = False
    Private busy As Boolean = False
    Private demoClock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
    Private tickClock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
    Private rnd As New Random()
    Private ReadOnly libDir As String = Path.Combine(Application.StartupPath, "Library")
    Private ReadOnly settingsFile As String = Path.Combine(Application.StartupPath, "settings.ini")
    Private paletteIdx As Integer = 0
    Private accentFrames As New List(Of Control)     ' พาเนลกรอบที่ใช้สีธีมเป็นพื้น

    ' Wideband AFR
    Private wbPort As SerialPort
    Private wbAfr As Double = Double.NaN
    Private wbLast As DateTime = DateTime.MinValue
    Private wbBuf As String = ""

    ' ================================================================== header
    Private logoPic As New PictureBox With {.Size = New Size(56, 56), .SizeMode = PictureBoxSizeMode.Zoom,
                                            .BackColor = Theme.Outer, .Margin = New Padding(0, 3, 8, 0)}
    Private topBar As Panel                           ' แถบหัวโปรแกรม
    Private segBar As New SegBar()                    ' แถบ 6 ช่องใต้หัว (ช่องที่สว่าง = หน้าปัจจุบัน)
    Private shell As New ShellPanel With {.Dock = DockStyle.Fill}                 ' กรอบหลักมุมมน (หน้าต่างๆ + แท็บล่าง)
    Private tabBar As TabBarPanel                     ' แท็บเมนูแถบล่าง
    Private lblClock As New Label With {.AutoSize = True, .Font = Theme.NumFont(15), .ForeColor = Color.FromArgb(199, 214, 239),
                                        .BackColor = Theme.Outer, .Text = DateTime.Now.ToString("HH:mm"), .Margin = New Padding(10, 14, 6, 0)}
    Private titleCtl As New TitleLabel()
    Private pillConn As New StatusPill With {.Text = "OFFLINE", .DotColor = Theme.Bad, .Width = 112}
    Private pillLive As New StatusPill With {.Text = "ECU LIVE", .DotColor = Theme.DimC, .Width = 112}
    Private pillAfr As New StatusPill With {.Text = "AFR", .DotColor = Theme.DimC, .Width = 70}
    Private btnConnect As New NeonButton With {.Text = "เชื่อมต่อ", .Width = 120, .Height = 44}
    Private navK As New NavTab With {.Text = "เขียนรอมหลัก", .EnText = "ECU FLASH  ·  K-LINE", .Selected = True}
    Private navRom As New NavTab With {.Text = "ดึงรอม & นิรภัย", .EnText = "ROM & LOCK"}
    Private btnDash As New NavTab With {.Text = "สแกนวิเคราะห์", .EnText = "SMART DIAG"}
    Private navReset As New NavTab With {.Text = "DTC", .EnText = "DTC", .Glow = Theme.Bad}
    Private navKey As New NavTab With {.Text = "รีโมท & คลังรหัส", .EnText = "KEY & DATA"}
    Private btnTune As New NavTab With {.Text = "-", .EnText = "-"}
    Private btnSet As New NavTab With {.Text = "ตั้งค่า", .EnText = "SETTINGS"}
    Private pageDiag As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private pageRom As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private pageReset As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private pageKey As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private navAll As NavTab()

    Private pages As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Padding = New Padding(10, 10, 10, 6)}
    Private pageDash As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private pageTune As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private pageAfr As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    Private pageK As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = True}
    Private pageHexK As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False}
    
    Private pageSet As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = False, .AutoScroll = True}
    Private lblFooter As New Label With {.Dock = DockStyle.Bottom, .Height = 24, .ForeColor = Theme.DimC,
                                         .BackColor = Theme.Outer, .TextAlign = ContentAlignment.MiddleCenter, .Text = "พร้อม"}

    ' ================================================================ SETTING
    Private cboPort As ComboBox = DarkCombo(New String() {}, 140)
    Private chkFastRead As New CheckBox With {.Text = "โหมดดูดเร็ว (ขอทีละ 128 ไบต์ — ถอยเป็น 64/32/12 เองถ้า ECU ไม่รับ)", .Checked = True, .ForeColor = Theme.TextC, .AutoSize = True, .Margin = New Padding(4, 10, 4, 0)}
    Private chkEcho As New CheckBox With {.Text = "สายมี Echo (KKL ทั่วไปติ๊กไว้)", .Checked = True, .ForeColor = Theme.TextC, .AutoSize = True, .Margin = New Padding(4, 10, 4, 0)}
    Private cboModel As ComboBox = DarkCombo(New String() {
        "Wave 110i", "Wave 125i", "Super Cub 110", "Dream 110i", "Scoopy", "Click 125i", "Click 160",
        "Giorno+ 125", "Lead 125", "PCX 160", "ADV 160", "MSX125 / Grom", "Monkey 125", "CT125", "Dax 125",
        "Super Cub C125", "CB150R", "CBR150R", "CBR250RR", "CRF250L / Rally", "CRF300L / Rally",
        "CB300R", "Rebel 300", "Forza 350", "ADV 350", "อื่นๆ"}, 200)
    Private cboSize As ComboBox = DarkCombo(New String() {"อัตโนมัติ", "32 KB", "48 KB", "56 KB", "64 KB", "256 KB", "512 KB", "1024 KB"}, 140)
    Private txtCkOffset As TextBox = DarkText("", 120)
    Private numShift As NumericUpDown = DarkNum(10000, 3000, 16000)
    Private numTemp As NumericUpDown = DarkNum(105, 60, 150)
    Private cboAfrSrc As ComboBox = DarkCombo(New String() {"ไม่มี", "Wideband (Serial)"}, 180)
    Private cboAfrPort As ComboBox = DarkCombo(New String() {}, 120)
    Private cboAfrBaud As ComboBox = DarkCombo(New String() {"9600", "19200", "38400", "57600", "115200"}, 100)
    Private colorDots As New List(Of ColorDot)

    ' ============================================================== ctor
    Public Sub New()
        Text = "Jet ECU Remap"
        BackColor = Theme.Outer
        ForeColor = Theme.TextC
        Font = Theme.UiFont(10)
        Padding = New Padding(14, 0, 14, 4)
        ClientSize = New Size(1440, 860)
        MinimumSize = New Size(1280, 740)
        StartPosition = FormStartPosition.CenterScreen
        DoubleBuffered = True
        Dim appIco As System.Drawing.Icon = Nothing
        Try
            appIco = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath)
        Catch
        End Try
        If appIco Is Nothing Then appIco = AppAssets.LogoIcon()
        If appIco IsNot Nothing Then Icon = appIco
        Directory.CreateDirectory(libDir)

        BuildHeader()
        BuildDash()
        BuildTune()
        BuildAfrLog()
        BuildRead()
        BuildWrite()
        BuildTools()
        BuildKline()
        BuildModules()
        BuildSettings()
        BuildBottom()

        pages.Controls.AddRange(New Control() {pageK, pageRom, pageDiag, pageReset, pageKey, pageSet})
        ' ลำดับสำคัญ (การ Dock เริ่มจากตัวท้ายสุดของรายการ): กรอบหลัก = พื้นที่ที่เหลือ, แท็บล่างอยู่ล่างสุดในกรอบ
        shell.Controls.Add(pages)
        shell.Controls.Add(bottomFrame)
        shell.Controls.Add(tabBar)
        pages.BringToFront()
        Controls.Add(shell)
        Controls.Add(segBar)
        Controls.Add(topBar)
        Controls.Add(lblFooter)

        ecu.Log = AddressOf Log
        LoadEcuDbFile()
        LoadSettings()
        LoadTablePresets()
        RefreshPorts()
        RefreshLibrary()
        ApplyPalette(paletteIdx)
        UpdateLogo()

        Dim uiTimer As New System.Windows.Forms.Timer With {.Interval = 50}
        AddHandler uiTimer.Tick, AddressOf OnUiTick
        uiTimer.Start()

        AddHandler Shown, Sub() BeginInvoke(New MethodInvoker(Sub() OnConnectClick(Nothing, EventArgs.Empty)))
        StartAutoWatch()   ' ตรวจจับ ECU เองตอนเปิดสวิตช์กุญแจ (ดู MainForm.Auto.vb)
        InitUpdate()       ' เลขเวอร์ชัน + เช็คเวอร์ชันอัตโนมัติ (ดู MainForm.Update.vb)

        AddHandler FormClosing, Sub()
                                    SaveSettings()
                                    Try
                                        If rec IsNot Nothing Then rec.Close() : rec = Nothing
                                    Catch
                                    End Try
                                    StopLive()
                                    StopWideband()
                                    ecu.Close()
                                End Sub
    End Sub

    ' ============================================================ ตัวช่วยสร้างคอนโทรล
    Private Shared Function DarkText(t As String, w As Integer) As TextBox
        Return New TextBox With {.Text = t, .Width = w, .BackColor = Theme.InputBg, .ForeColor = Theme.TextC,
                                 .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(4, 12, 4, 0)}
    End Function
    Private Shared Function DarkNum(v As Integer, mn As Integer, mx As Integer) As NumericUpDown
        Return New NumericUpDown With {.Minimum = mn, .Maximum = mx, .Value = v, .Width = 90,
                                       .BackColor = Theme.InputBg, .ForeColor = Theme.TextC,
                                       .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(4, 12, 4, 0)}
    End Function
    Private Shared Function DarkCombo(items As String(), w As Integer) As ComboBox
        Dim c As New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = w, .FlatStyle = FlatStyle.Flat,
                                    .BackColor = Theme.InputBg, .ForeColor = Theme.TextC, .Margin = New Padding(4, 12, 4, 0)}
        c.Items.AddRange(items)
        If c.Items.Count > 0 Then c.SelectedIndex = 0
        Return c
    End Function
    Private Shared Function Lbl(t As String, Optional c As Object = Nothing) As Label
        Return New Label With {.Text = t, .AutoSize = True, .ForeColor = If(c Is Nothing, Theme.DimC, CType(c, Color)),
                               .Margin = New Padding(8, 15, 2, 0)}
    End Function
    Private Function AccentFrame(inner As Control) As Panel
        Dim f As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.LineC, .Padding = New Padding(2)}
        inner.Dock = DockStyle.Fill
        f.Controls.Add(inner)
        accentFrames.Add(f)
        Return f
    End Function

    ' ================================================================== HEADER
    Private Sub BuildHeader()
        ' แถบบนแบบ Jet Honda App: [สถานะ + ชิป] | [โลโก้ + ชื่อ] | [อัปเดต / พอร์ต / เชื่อมต่อ / นาฬิกา]
        topBar = New Panel With {.Dock = DockStyle.Top, .Height = 70, .BackColor = Theme.Outer, .Padding = New Padding(4, 4, 4, 0)}
        Dim tl As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 3, .RowCount = 1, .BackColor = Theme.Outer}
        tl.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 340))
        tl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        tl.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        tl.RowStyles.Add(New RowStyle(SizeType.Percent, 100))

        Dim leftF As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .WrapContents = False, .BackColor = Theme.Outer}
        leftF.Controls.AddRange(New Control() {pillConn, pillLive, pillAfr})

        Dim brandF As New FlowLayoutPanel With {.AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink, .WrapContents = False,
                                                .Anchor = AnchorStyles.None, .BackColor = Theme.Outer}
        brandF.Controls.AddRange(New Control() {logoPic, titleCtl})

        Dim btnPortRef As New NeonButton With {.Text = "↻", .Width = 44, .Height = 44}
        AddHandler btnPortRef.Click, Sub() RefreshPorts()
        Dim lblPortTop As New Label With {.Text = "พอร์ต", .AutoSize = True, .ForeColor = Theme.DimC, .BackColor = Theme.Outer,
                                          .Margin = New Padding(10, 18, 2, 0)}
        btnHdrUpd.Height = 44
        Dim rightF As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                                                .WrapContents = False, .BackColor = Theme.Outer, .Padding = New Padding(0, 6, 0, 0)}
        cboPort.Width = 110
        rightF.Controls.AddRange(New Control() {btnHdrUpd, lblPortTop, cboPort, btnPortRef, btnConnect, lblClock})

        tl.Controls.Add(leftF, 0, 0)
        tl.Controls.Add(brandF, 1, 0)
        tl.Controls.Add(rightF, 2, 0)
        topBar.Controls.Add(tl)

        ' แท็บเมนูแถบล่าง 6 หมวด (แบ่งความกว้างเท่ากัน)
        navAll = New NavTab() {navK, navRom, btnDash, navReset, navKey, btnSet}
        tabBar = New TabBarPanel With {.Dock = DockStyle.Bottom, .Height = 76, .Padding = New Padding(6, 4, 6, 0)}
        Dim tg As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = navAll.Length, .RowCount = 1, .BackColor = Theme.Bg}
        For k = 0 To navAll.Length - 1
            tg.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F / navAll.Length))
        Next
        tg.RowStyles.Add(New RowStyle(SizeType.Percent, 100))
        For k = 0 To navAll.Length - 1
            navAll(k).Dock = DockStyle.Fill
            tg.Controls.Add(navAll(k), k, 0)
        Next
        tabBar.Controls.Add(tg)

        AddHandler btnConnect.Click, AddressOf OnConnectClick
        AddHandler btnHdrUpd.Click, AddressOf OnHeaderUpdateClick
        AddHandler navK.Click, Sub() ShowPage(pageK, navK)
        AddHandler navRom.Click, Sub() ShowPage(pageRom, navRom)
        AddHandler btnDash.Click, Sub() ShowPage(pageDiag, btnDash)
        AddHandler navReset.Click, Sub() ShowPage(pageReset, navReset)
        AddHandler navKey.Click, Sub() ShowPage(pageKey, navKey)
        AddHandler btnSet.Click, Sub() ShowPage(pageSet, btnSet)
    End Sub

    Private Sub ShowPage(p As Panel, b As NeonButton)
        For Each pg In New Panel() {pageK, pageRom, pageDiag, pageReset, pageKey, pageSet}
            pg.Visible = (pg Is p)
        Next
        For k = 0 To navAll.Length - 1
            navAll(k).Selected = (navAll(k) Is b)
            navAll(k).Invalidate()
            If navAll(k) Is b Then segBar.Index = k
        Next
        bottomFrame.Visible = (p Is pageK OrElse p Is pageRom OrElse p Is pageReset OrElse p Is pageKey OrElse (p Is pageDiag AndAlso Not pageLive.Visible))
        If p Is pageK Then RefreshLibrary() : RefreshFileCard()
    End Sub

    Private Sub UpdateLogo()
        Dim img = AppAssets.LoadLogo()
        logoPic.Image = img
    End Sub

    ' ============================================================== LIVE DATA
    Private Function CurrentData() As LiveData
        Dim L As LiveData = If(demoOn, MakeDemo(), live)
        If L Is Nothing Then Return Nothing
        ' AFR จาก Wideband (ถ้ามีและข้อมูลไม่เก่ากว่า 1 วิ)
        If Not demoOn AndAlso (DateTime.Now - wbLast).TotalSeconds < 1 Then L.Afr = wbAfr
        Return L
    End Function

    Private Function MakeDemo() As LiveData
        ' วนรอบ 16 วินาที: เดินเบา -> บิดสุด -> ปล่อย
        Dim t = (demoClock.Elapsed.TotalSeconds Mod 16.0)
        Dim L As New LiveData With {.Valid = True}
        If t < 4 Then
            L.Tps = 0 : L.Rpm = 1500 + rnd.Next(-30, 30) : L.Speed = 0
            L.Afr = 14.7 + Math.Sin(t * 4) * 0.8
        ElseIf t < 13 Then
            Dim k = (t - 4) / 9
            L.Tps = 99.8 - k * 10
            L.Rpm = 4500 + 5200 * Math.Sqrt(k) + rnd.Next(-60, 60)
            L.Speed = 128 * (1 - Math.Exp(-k * 2.2))
            L.Afr = 12.7 + Math.Sin(t * 22) * 0.35
        Else
            Dim k = (t - 13) / 3
            L.Tps = 0 : L.Rpm = 9000 - 7500 * k : L.Speed = Math.Max(0, 110 * (1 - k * 1.1))
            L.Afr = 16 + rnd.NextDouble()
        End If
        L.Ect = 79 + Math.Sin(t / 3) : L.Eot = 76 + Math.Sin(t / 4) : L.Iat = 34
        L.Batt = 14.1 : L.Map = 30 + L.Tps * 0.7
        L.Inj = 1.8 + L.Tps / 100 * 4.3 : L.Ign = 12 + L.Rpm / 9800 * 16
        L.O2 = If(L.Afr < 14.7, 0.81, 0.15)
        L.Stft = 0.95 + Math.Sin(t) * 0.02 : L.Ltft = 0.986
        Return L
    End Function

    Private Sub OnUiTick(sender As Object, e As EventArgs)
        Dim dt = tickClock.Elapsed.TotalSeconds
        tickClock.Restart()
        Dim clk = DateTime.Now.ToString("HH:mm")
        If lblClock.Text <> clk Then lblClock.Text = clk
        Dim L = CurrentData()
        Dim hasData = demoOn OrElse (connected AndAlso L IsNot Nothing AndAlso L.Valid)
        Dim liveCol = If(hasData, Theme.Good, Theme.DimC)
        If pillLive.DotColor <> liveCol Then pillLive.DotColor = liveCol : pillLive.Invalidate()
        Dim afrOk = demoOn OrElse (DateTime.Now - wbLast).TotalSeconds < 1
        Dim afrCol = If(afrOk, Theme.Good, If(wbPort IsNot Nothing, Theme.Warn, Theme.DimC))
        If pillAfr.DotColor <> afrCol Then pillAfr.DotColor = afrCol : pillAfr.Invalidate()
        If Not hasData Then Return

        UpdateDash(L, dt)
        UpdateTuneLive(L)
    End Sub

    ' ============================================================ CONNECT / LIVE
    Private Async Sub OnConnectClick(sender As Object, e As EventArgs)
        If busy OrElse connecting Then Return
        If connected Then
            autoWatch = False     ' ผู้ใช้ตัดเอง -> ไม่ต่อให้ใหม่จนกว่าจะกด "เชื่อมต่อ"
            StopLive()
            ecu.Close()
            connected = False
            UpdateConnUi()
            ClearBoxInfo("ตัดการเชื่อมต่อแล้ว — กด 'เชื่อมต่อ' เพื่อต่อใหม่")
            Log("ตัดการเชื่อมต่อ")
            Return
        End If
        autoWatch = chkAutoWatch.Checked
        ' ค้นหาสาย K-line เอง: ลองพอร์ตที่เลือกไว้ก่อน แล้วไล่ลองพอร์ตอื่นทั้งหมด (ไม่ต้องเลือกพอร์ต/รุ่น)
        Dim ports = BuildPortList(True)
        If ports.Count = 0 Then
            SetState("ไม่พบพอร์ต COM — เสียบสาย K-line (USB) แล้วกด ↻", Theme.Bad)
            Log("ไม่พบพอร์ต COM ในเครื่อง")
            Return
        End If
        Await TryConnect(ports, False)
    End Sub

    Private Sub UpdateConnUi()
        pillConn.Text = If(connected, "ONLINE", "OFFLINE")
        pillConn.DotColor = If(connected, Theme.Good, Theme.Bad)
        pillConn.Invalidate()
        btnConnect.Text = If(connected, "ตัดการเชื่อมต่อ", "เชื่อมต่อ")
        btnConnect.Selected = connected
        btnConnect.Invalidate()
    End Sub

    Private Sub StartLive()
        StopLive()
        liveCts = New CancellationTokenSource()
        Dim ct = liveCts.Token
        liveTask = Task.Run(Sub()
                                Dim fails = 0
                                While Not ct.IsCancellationRequested
                                    Try
                                        Dim L = ecu.ReadLive()
                                        If L IsNot Nothing Then
                                            live = L : fails = 0
                                        Else
                                            fails += 1
                                            If fails > 10 Then live = New LiveData()
                                        End If
                                    Catch
                                    End Try
                                    Thread.Sleep(40)
                                End While
                            End Sub)
    End Sub

    Private Sub StopLive()
        If liveCts IsNot Nothing Then
            liveCts.Cancel()
            Try
                liveTask?.Wait(8000)
            Catch
            End Try
            liveCts = Nothing
        End If
    End Sub

    ' ============================================================ WIDEBAND AFR
    ' รับข้อความ ASCII ทีละบรรทัด เช่น "14.7" (AEM/Innovate แบบ Serial) ค่า 0.5-2.0 ถือเป็น Lambda
    Private Sub StartWideband()
        StopWideband()
        If cboAfrSrc.SelectedIndex <> 1 Then Return
        Dim port = TryCast(cboAfrPort.SelectedItem, String)
        If String.IsNullOrEmpty(port) Then Return
        If port = TryCast(cboPort.SelectedItem, String) Then
            Log("พอร์ต Wideband ต้องไม่ซ้ำกับพอร์ต K-line") : Return
        End If
        Try
            wbPort = New SerialPort(port, CInt(cboAfrBaud.SelectedItem), Parity.None, 8, StopBits.One)
            AddHandler wbPort.DataReceived, AddressOf OnWbData
            wbPort.Open()
            Log($"เปิด Wideband {port} @{cboAfrBaud.SelectedItem}")
        Catch ex As Exception
            Log("เปิด Wideband ไม่ได้: " & ex.Message)
            wbPort = Nothing
        End Try
    End Sub

    Private Sub StopWideband()
        If wbPort IsNot Nothing Then
            Try
                RemoveHandler wbPort.DataReceived, AddressOf OnWbData
                wbPort.Close()
            Catch
            End Try
            wbPort = Nothing
        End If
    End Sub

    Private Sub OnWbData(sender As Object, e As SerialDataReceivedEventArgs)
        Try
            wbBuf &= wbPort.ReadExisting()
            Dim idx = wbBuf.IndexOfAny(New Char() {ControlChars.Cr, ControlChars.Lf})
            While idx >= 0
                Dim line = wbBuf.Substring(0, idx).Trim()
                wbBuf = wbBuf.Substring(idx + 1)
                Dim m = System.Text.RegularExpressions.Regex.Match(line, "\d+(\.\d+)?")
                Dim v As Double
                If m.Success AndAlso Double.TryParse(m.Value, System.Globalization.NumberStyles.Float,
                                                     System.Globalization.CultureInfo.InvariantCulture, v) Then
                    If v >= 0.5 AndAlso v <= 2.0 Then v *= 14.7
                    If v >= 7 AndAlso v <= 25 Then wbAfr = v : wbLast = DateTime.Now
                End If
                idx = wbBuf.IndexOfAny(New Char() {ControlChars.Cr, ControlChars.Lf})
            End While
            If wbBuf.Length > 200 Then wbBuf = ""
        Catch
        End Try
    End Sub

    ' ================================================================ SETTING
    Private Sub BuildSettings()
        Dim cols As New TableLayoutPanel With {.Dock = DockStyle.Top, .Height = 760, .ColumnCount = 2, .BackColor = Theme.Bg}
        cols.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 52))
        cols.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 48))

        ' ---- ซ้าย
        Dim leftCol As New TableLayoutPanel With {.Dock = DockStyle.Fill, .RowCount = 3, .BackColor = Theme.Bg}
        leftCol.RowStyles.Add(New RowStyle(SizeType.Absolute, 330))
        leftCol.RowStyles.Add(New RowStyle(SizeType.Absolute, 190))
        leftCol.RowStyles.Add(New RowStyle(SizeType.Absolute, 220))

        Dim fConn As New NeonFrame With {.Title = "การเชื่อมต่อ ECU", .Dock = DockStyle.Fill}
        Dim btnRef As New NeonButton With {.Text = "รีเฟรชพอร์ต", .Width = 130, .Height = 42}
        AddHandler btnRef.Click, Sub() RefreshPorts()
        Dim tConn = FormTable(New Object()() {
            New Object() {"พอร์ต COM (K-line)", New Label With {.Text = "เลือกพอร์ตที่แถบด้านบน (↻ = รีเฟรช)", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(4, 12, 4, 0)}},
            New Object() {"", chkEcho},
            New Object() {"", chkFastRead},
            New Object() {"", chkAutoWatch},
            New Object() {"ตำแหน่ง Checksum (hex)", txtCkOffset}})
        fConn.Controls.Add(tConn)

        Dim fAfr As New NeonFrame With {.Title = "AFR (Wideband)", .Dock = DockStyle.Fill}
        Dim btnWb As New NeonButton With {.Text = "เปิด/รีสตาร์ท", .Width = 130, .Height = 42}
        AddHandler btnWb.Click, Sub() StartWideband()
        fAfr.Controls.Add(FormTable(New Object()() {
            New Object() {"แหล่ง AFR", Row(cboAfrSrc, btnWb)},
            New Object() {"พอร์ต / Baud", Row(cboAfrPort, cboAfrBaud)}}))

        Dim fAlarm As New NeonFrame With {.Title = "แจ้งเตือน", .Dock = DockStyle.Fill}
        Dim btnReset As New NeonButton With {.Text = "↺ RESET MIN/MAX", .Width = 200, .Height = 42}
        AddHandler btnReset.Click, Sub()
                                       ResetMinMax()
                                       Log("รีเซ็ตค่าต่ำสุด/สูงสุดแล้ว")
                                   End Sub
        fAlarm.Controls.Add(FormTable(New Object()() {
            New Object() {"SHIFT LIGHT RPM", numShift},
            New Object() {"TEMP เตือน (°C)", numTemp},
            New Object() {"", btnReset}}))

        leftCol.Controls.Add(fConn, 0, 0)
        leftCol.Controls.Add(fAfr, 0, 1)
        leftCol.Controls.Add(fAlarm, 0, 2)

        ' ---- ขวา
        Dim rightCol As New TableLayoutPanel With {.Dock = DockStyle.Fill, .RowCount = 2, .BackColor = Theme.Bg}
        rightCol.RowStyles.Add(New RowStyle(SizeType.Absolute, 330))
        rightCol.RowStyles.Add(New RowStyle(SizeType.Absolute, 170))

        Dim fLic As New NeonFrame With {.Title = "License", .Dock = DockStyle.Fill}
        Dim btnLicense As New NeonButton With {.Text = "🔑 จัดการ License", .Width = 230, .Height = 42, .Glow = Theme.Good}
        AddHandler btnLicense.Click, Sub() ShowLicense()
        lblLicStatus.Text = lic.StatusText
        fLic.Controls.Add(FormTable(New Object()() {
            New Object() {"สถานะ", lblLicStatus},
            New Object() {"", btnLicense}}))

        rightCol.Controls.Add(BuildUpdateFrame(), 0, 0)
        rightCol.Controls.Add(fLic, 0, 1)

        cols.Controls.Add(leftCol, 0, 0)
        cols.Controls.Add(rightCol, 1, 0)

        Dim note As New Label With {.Dock = DockStyle.Top, .AutoSize = False, .Height = 110, .ForeColor = Theme.DimC,
                                    .Padding = New Padding(24, 6, 10, 0), .Font = Theme.UiFont(10),
                                    .Text = "วิธีต่อ: ขั้วต่อวินิจฉัย 4 พิน (สีแดง) → สาย K-line (FTDI/KKL) → USB" & vbCrLf &
                                            "บิดกุญแจ ON, สวิตช์ดับเครื่องที่ RUN, ไม่ต้องสตาร์ท, แบตควร > 12.4V" & vbCrLf &
                                            "Wideband: ใช้พอร์ตแยกจาก K-line ส่งค่า AFR/Lambda เป็นข้อความทีละบรรทัด" & vbCrLf &
                                            "ไฟล์ทั้งหมดเก็บที่โฟลเดอร์ Library ข้างไฟล์โปรแกรม"}
        pageSet.Controls.Add(note)
        pageSet.Controls.Add(cols)
    End Sub

    Private Function Row(ParamArray ctls As Control()) As FlowLayoutPanel
        Dim f As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False, .Margin = New Padding(0)}
        f.Controls.AddRange(ctls)
        Return f
    End Function

    Private Function FormTable(rows As Object()()) As TableLayoutPanel
        Dim t As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .BackColor = Theme.PanelC, .AutoScroll = True}
        t.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 220))
        t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        For Each r In rows
            Dim l = Lbl(CStr(r(0)), Theme.TextC)
            l.Font = Theme.UiFont(11, True)
            t.Controls.Add(l)
            Dim c = CType(r(1), Control)
            If TypeOf c Is FlowLayoutPanel Then c.BackColor = Theme.PanelC
            t.Controls.Add(c)
        Next
        Return t
    End Function

    Private Sub ApplyPalette(idx As Integer)
        If idx < 0 OrElse idx >= Theme.Palettes.Length Then idx = 0
        paletteIdx = idx
        Theme.Accent = CType(Theme.Palettes(idx)(1), Color)
        Theme.Accent2 = CType(Theme.Palettes(idx)(2), Color)
        For i = 0 To colorDots.Count - 1
            colorDots(i).Checked = (i = idx)
        Next
        For Each f In accentFrames
            f.BackColor = Theme.LineC
        Next
        txtLog.ForeColor = Theme.Accent2
        InvalidateAll(Me)
    End Sub

    Private Sub InvalidateAll(c As Control)
        c.Invalidate()
        For Each ch As Control In c.Controls
            InvalidateAll(ch)
        Next
    End Sub

    Private Sub RefreshPorts()
        Dim names = SerialPort.GetPortNames()
        For Each cb In New ComboBox() {cboPort, cboAfrPort}
            Dim cur = TryCast(cb.SelectedItem, String)
            cb.Items.Clear()
            cb.Items.AddRange(names)
            If cur IsNot Nothing AndAlso cb.Items.Contains(cur) Then
                cb.SelectedItem = cur
            ElseIf cb.Items.Count > 0 Then
                cb.SelectedIndex = cb.Items.Count - 1
            End If
        Next
    End Sub

    Private Sub LoadSettings()
        If Not File.Exists(settingsFile) Then Return
        Dim sizeLoaded As Boolean = File.ReadAllLines(settingsFile).Any(Function(l) l.StartsWith("sizekb="))
        For Each line In File.ReadAllLines(settingsFile)
            Dim i = line.IndexOf("="c)
            If i < 1 Then Continue For
            Dim k = line.Substring(0, i), v = line.Substring(i + 1)
            Try
                Select Case k
                    Case "port" : cboPort.Items.Add(v) : cboPort.SelectedItem = v
                    Case "echo" : chkEcho.Checked = (v = "1")
                    Case "fastread" : chkFastRead.Checked = (v = "1")
                    Case "autowatch" : chkAutoWatch.Checked = (v = "1")
                    Case "updauto" : chkUpdAuto.Checked = (v = "1")
                    Case "model" : cboModel.SelectedItem = v
                    Case "size"       ' ไฟล์ตั้งค่าเวอร์ชันเก่า (เก็บเป็นลำดับในรายการเดิม: อัตโนมัติ/64/256/512/1024)
                        If Not sizeLoaded Then
                            Dim old = CInt(v)
                            Dim kbOld As Integer() = {0, 64, 256, 512, 1024}
                            If old >= 0 AndAlso old < kbOld.Length Then SelectSizeKb(kbOld(old))
                        End If
                    Case "sizekb" : sizeLoaded = True : SelectSizeKb(CInt(v))
                    Case "ck" : txtCkOffset.Text = v
                    Case "shift" : numShift.Value = CDec(v)
                    Case "temp" : numTemp.Value = CDec(v)
                    Case "afrsrc" : cboAfrSrc.SelectedIndex = CInt(v)
                    Case "afrport" : cboAfrPort.Items.Add(v) : cboAfrPort.SelectedItem = v
                    Case "afrbaud" : cboAfrBaud.SelectedItem = v
                    Case "afrtarget" : numAfrTarget.Value = CDec(v)
                    Case "table" : lastTableName = v
                    Case "unlock" : txtUnlock.Text = v
                End Select
            Catch
            End Try
        Next
    End Sub

    ' เลือกขนาดแฟลชในรายการจากเลข KB (0 = อัตโนมัติ)
    Private Sub SelectSizeKb(kb As Integer)
        Dim want As String = If(kb <= 0, "อัตโนมัติ", kb & " KB")
        If cboSize.Items.Contains(want) Then cboSize.SelectedItem = want
    End Sub

    Private Function SelectedSizeKbUi() As Integer
        Dim t = Convert.ToString(cboSize.SelectedItem).Trim()
        Dim n As Integer
        If t.EndsWith("KB", StringComparison.OrdinalIgnoreCase) AndAlso Integer.TryParse(t.Substring(0, t.Length - 2).Trim(), n) Then Return n
        Return 0
    End Function

    Private Sub SaveSettings()
        Try
            File.WriteAllLines(settingsFile, New String() {
                "port=" & Convert.ToString(cboPort.SelectedItem),
                "echo=" & If(chkEcho.Checked, "1", "0"),
                "fastread=" & If(chkFastRead.Checked, "1", "0"),
                "autowatch=" & If(chkAutoWatch.Checked, "1", "0"),
                "updauto=" & If(chkUpdAuto.Checked, "1", "0"),
                "model=" & Convert.ToString(cboModel.SelectedItem),
                "sizekb=" & SelectedSizeKbUi(),
                "ck=" & txtCkOffset.Text,
                "shift=" & numShift.Value,
                "temp=" & numTemp.Value,
                "afrsrc=" & cboAfrSrc.SelectedIndex,
                "afrport=" & Convert.ToString(cboAfrPort.SelectedItem),
                "afrbaud=" & Convert.ToString(cboAfrBaud.SelectedItem),
                "afrtarget=" & numAfrTarget.Value,
                "table=" & Convert.ToString(cboTable.SelectedItem),
                "unlock=" & txtUnlock.Text})
        Catch
        End Try
        SaveTablePresets()
    End Sub

    ' ==================================================================== LOG
    Private Sub Log(msg As String)
        If InvokeRequired Then
            BeginInvoke(New Action(Of String)(AddressOf Log), msg) : Return
        End If
        txtLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {msg}{Environment.NewLine}")
        lblFooter.Text = msg
    End Sub
End Class
