' ============================================================================
'  MainForm.Tools.vb  -  หน้า "เครื่องมือ" (4 แท็บ ใช้ง่าย)
'   1) DTC / ข้อมูล ECU   2) เปรียบเทียบไฟล์   3) Hex / Checksum   4) บันทึก Log CSV
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private toolPanels As New List(Of Panel)
    Private toolBtns As New List(Of NeonButton)

    ' ---- DTC
    Private lstDtc As New ListBox With {.Dock = DockStyle.Fill, .BackColor = Theme.PanelC, .ForeColor = Theme.TextC,
                                        .BorderStyle = BorderStyle.None, .Font = Theme.UiFont(12)}
    Private btnDtcRead As New NeonButton With {.Text = "อ่าน DTC", .Width = 150, .Height = 46}
    Private btnDtcClear As New NeonButton With {.Text = "ลบ DTC", .Width = 130, .Height = 46, .Glow = Theme.Bad}
    Private btnToolId As New NeonButton With {.Text = "อ่านข้อมูล ECU", .Width = 190, .Height = 46}
    Private Shared ReadOnly DtcNames As New Dictionary(Of Integer, String) From {
        {1, "MAP sensor"}, {7, "ECT sensor (อุณหภูมิน้ำ/เครื่อง)"}, {8, "TPS sensor (ปีกผีเสื้อ)"}, {9, "IAT sensor (อุณหภูมิอากาศ)"},
        {11, "Vehicle speed sensor"}, {12, "หัวฉีด (Injector)"}, {18, "CMP sensor"}, {19, "CKP sensor"}, {21, "O2 sensor"},
        {29, "IACV / ISC"}, {33, "EEPROM ใน ECU"}, {54, "Bank angle sensor (ล้ม)"}}

    ' ---- Compare
    Private txtCmpA As TextBox = DarkText("", 380)
    Private txtCmpB As TextBox = DarkText("", 380)
    Private txtCmpOut As New TextBox With {.Multiline = True, .ScrollBars = ScrollBars.Both, .ReadOnly = True, .WordWrap = False,
                                           .BorderStyle = BorderStyle.None, .Font = New Font("Consolas", 10),
                                           .BackColor = Theme.PanelC, .ForeColor = Theme.TextC, .Dock = DockStyle.Fill}

    ' ---- Hex
    Private hexPath As String = ""
    Private hexData As Byte() = Nothing
    Private hexPage As Integer = 0
    Private txtHex As New TextBox With {.Multiline = True, .ScrollBars = ScrollBars.Vertical, .ReadOnly = True, .WordWrap = False,
                                        .BorderStyle = BorderStyle.None, .Font = New Font("Consolas", 10),
                                        .BackColor = Theme.PanelC, .ForeColor = Theme.Accent2, .Dock = DockStyle.Fill}
    Private lblHexInfo As New Label With {.AutoSize = True, .ForeColor = Theme.TextC, .Font = Theme.UiFont(10.5F), .MaximumSize = New Size(900, 0)}
    Private txtGoto As TextBox = DarkText("0", 90)
    Private Const HexPageSize As Integer = 4096

    ' ---- Log CSV
    Private rec As StreamWriter = Nothing
    Private recCount As Integer = 0
    Private recPath As String = ""
    Private btnLogRec As New NeonButton With {.Text = "● เริ่มบันทึก", .Width = 190, .Height = 50, .Glow = Theme.Bad}
    Private lblRec As New Label With {.AutoSize = True, .Font = Theme.UiFont(13, True), .ForeColor = Theme.DimC, .Text = "ยังไม่ได้บันทึก"}

    Private Sub BuildTools()
        Dim names = New String() {"DTC / ข้อมูล ECU", "เปรียบเทียบไฟล์", "บันทึก Log CSV", "เมนูไฟล์ / โปรแกรม", "ตารางรุ่น / Part / Checksum (HondaECU)"}
        Dim builders = New Func(Of Control)() {Function() BuildToolDtc(), Function() BuildToolCompare(), Function() BuildToolLog(), Function() BuildToolFile(), Function() BuildToolDb()}
        For i = 0 To names.Length - 1
            Dim fr As New NeonFrame With {.Title = names(i), .Dock = DockStyle.Fill, .Visible = False}
            fr.Controls.Add(builders(i)())
            toolPanels.Add(fr)
        Next
        Dim t As New System.Windows.Forms.Timer With {.Interval = 200}
        AddHandler t.Tick, AddressOf OnRecTick
        t.Start()
    End Sub

    ' สร้างหน้าแบบมีแท็บย่อย (ใช้กับหมวดต่างๆ)
    Private Function MakeTabHost(page As Panel, names As String(), ctls As Control(), Optional onChange As Action(Of Integer) = Nothing) As List(Of NeonButton)
        Dim host As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg}
        Dim tabs As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 54, .BackColor = Theme.Bg, .Padding = New Padding(4, 6, 0, 0)}
        Dim btns As New List(Of NeonButton)
        For i = 0 To names.Length - 1
            Dim idx = i
            Dim b As New NeonButton With {.Text = names(i), .Width = 200, .Height = 42, .Selected = (i = 0)}
            btns.Add(b) : tabs.Controls.Add(b)
            ctls(i).Dock = DockStyle.Fill
            ctls(i).Visible = (i = 0)
            host.Controls.Add(ctls(i))
            AddHandler b.Click, Sub()
                                    For k = 0 To ctls.Length - 1
                                        ctls(k).Visible = (k = idx)
                                        btns(k).Selected = (k = idx) : btns(k).Invalidate()
                                    Next
                                    If onChange IsNot Nothing Then onChange.Invoke(idx)
                                End Sub
        Next
        page.Controls.Add(host)
        page.Controls.Add(tabs)
        Return btns
    End Function

    Private Function FlowRow(ParamArray ctls As Control()) As FlowLayoutPanel
        Dim f As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        f.Controls.AddRange(ctls)
        Return f
    End Function

    Private Function SmallLbl(t As String) As Label
        Return New Label With {.Text = t, .AutoSize = True, .ForeColor = Theme.TextC, .Margin = New Padding(0, 15, 4, 0)}
    End Function

    Private Function PickBin(Optional startDir As String = Nothing) As String
        Using dlg As New OpenFileDialog With {.Filter = "ECU bin (*.bin;*.dat)|*.bin;*.dat|All files|*.*", .InitialDirectory = If(startDir, libDir)}
            If dlg.ShowDialog(Me) = DialogResult.OK Then Return dlg.FileName
        End Using
        Return Nothing
    End Function

    ' ===================================================== 1) DTC / ข้อมูล ECU
    Private Function BuildToolDtc() As Control
        Dim root = MakeGrid({100}, {18, 82})
        root.BackColor = Theme.PanelC
        Dim btns = FlowRow(btnToolId, btnDtcRead, btnDtcClear)
        Dim note As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(14, 16, 0, 0),
                                    .Text = "ต้องเชื่อมต่อ ECU ก่อน · ชื่อรหัสเป็นรหัสกะพริบทั่วไปของ Honda อาจต่างกันตามรุ่น"}
        btns.Controls.Add(note)
        root.Controls.Add(btns)
        Dim box As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.PanelC}
        box.Controls.Add(lstDtc)
        Dim infoL = MakeEcuInfoLabel()
        infoL.Dock = DockStyle.Top
        box.Controls.Add(infoL)
        root.Controls.Add(box)
        AddHandler btnToolId.Click, Sub() RunOp("อ่านข้อมูล ECU", AddressOf DoReadId)
        AddHandler btnDtcRead.Click, Sub() RunOp("อ่าน DTC", AddressOf DoDtcRead)
        AddHandler btnDtcClear.Click, Sub()
                                          If MessageBox.Show(Me, "ลบรหัส DTC ทั้งหมดใน ECU?", "DTC", MessageBoxButtons.YesNo) = DialogResult.Yes Then
                                              RunOp("ลบ DTC", AddressOf DoDtcClear)
                                          End If
                                      End Sub
        opButtons.Add(btnToolId) : opButtons.Add(btnDtcRead) : opButtons.Add(btnDtcClear)
        Return root
    End Function

    Private Sub DoDtcRead(ct As CancellationToken)
        Dim codes = ecu.ReadDtc()
        BeginInvoke(New MethodInvoker(Sub()
                                          lstDtc.Items.Clear()
                                          If codes.Count = 0 Then
                                              lstDtc.Items.Add("✔ ไม่พบรหัส DTC")
                                          Else
                                              For Each c In codes
                                                  Dim hx = c.Substring(c.Length - 2)
                                                  Dim n = Convert.ToInt32(hx, 16)
                                                  Dim d = If(DtcNames.ContainsKey(n), DtcNames(n), "ไม่ทราบ — ดูคู่มือรุ่นนั้น")
                                                  lstDtc.Items.Add($"{c}   (รหัส {n})   {d}")
                                              Next
                                          End If
                                      End Sub))
        SetState(If(codes.Count = 0, "ไม่พบรหัส DTC", $"พบ DTC {codes.Count} รายการ"), If(codes.Count = 0, Theme.Good, Theme.Warn))
    End Sub

    Private Sub DoDtcClear(ct As CancellationToken)
        Dim ok = ecu.ClearDtc()
        Log(If(ok, "ลบ DTC แล้ว", "ลบ DTC ไม่สำเร็จ"))
        SetState(If(ok, "ลบ DTC แล้ว ✔", "ลบ DTC ไม่สำเร็จ"), If(ok, Theme.Good, Theme.Bad))
    End Sub

    ' ===================================================== 2) เปรียบเทียบไฟล์
    Private Function BuildToolCompare() As Control
        Dim root = MakeGrid({100}, {26, 74})
        root.BackColor = Theme.PanelC
        Dim bA As New NeonButton With {.Text = "เลือกไฟล์ A", .Width = 140, .Height = 40, .BackColor = Theme.PanelC}
        Dim bB As New NeonButton With {.Text = "เลือกไฟล์ B", .Width = 140, .Height = 40, .BackColor = Theme.PanelC}
        Dim bGo As New NeonButton With {.Text = "เปรียบเทียบ", .Width = 170, .Height = 44, .Selected = True}
        Dim top As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .FlowDirection = FlowDirection.TopDown, .WrapContents = False, .BackColor = Theme.PanelC}
        top.Controls.Add(FlowRow(bA, txtCmpA))
        top.Controls.Add(FlowRow(bB, txtCmpB))
        top.Controls.Add(bGo)
        root.Controls.Add(top)
        root.Controls.Add(txtCmpOut)
        txtCmpOut.Text = "เลือกไฟล์ 2 ไฟล์ (เช่น ไฟล์ต้นฉบับ กับ ไฟล์ที่จูนแล้ว) แล้วกด เปรียบเทียบ" & vbCrLf & "จะแสดงช่วงตำแหน่งที่ข้อมูลต่างกัน"
        AddHandler bA.Click, Sub()
                                 Dim f = PickBin() : If f IsNot Nothing Then txtCmpA.Text = f
                             End Sub
        AddHandler bB.Click, Sub()
                                 Dim f = PickBin() : If f IsNot Nothing Then txtCmpB.Text = f
                             End Sub
        AddHandler bGo.Click, AddressOf OnCompare
        Return root
    End Function

    Private Sub OnCompare(sender As Object, e As EventArgs)
        If Not File.Exists(txtCmpA.Text) OrElse Not File.Exists(txtCmpB.Text) Then
            MessageBox.Show(Me, "เลือกไฟล์ A และ B ให้ครบ") : Return
        End If
        Dim a = File.ReadAllBytes(txtCmpA.Text), b = File.ReadAllBytes(txtCmpB.Text)
        Dim sb As New StringBuilder()
        sb.AppendLine($"A: {Path.GetFileName(txtCmpA.Text)}  {a.Length:N0} ไบต์")
        sb.AppendLine($"B: {Path.GetFileName(txtCmpB.Text)}  {b.Length:N0} ไบต์")
        If a.Length <> b.Length Then sb.AppendLine("⚠ ขนาดไม่เท่ากัน เทียบเฉพาะส่วนที่ซ้อนกัน")
        Dim n = Math.Min(a.Length, b.Length)
        Dim diffBytes = 0, ranges = 0, i = 0
        Dim lines As New List(Of String)
        While i < n
            If a(i) <> b(i) Then
                Dim s = i
                While i < n AndAlso a(i) <> b(i) : i += 1 : End While
                diffBytes += i - s : ranges += 1
                If lines.Count < 300 Then
                    Dim len = i - s
                    Dim ta = String.Join(" ", a.Skip(s).Take(Math.Min(len, 8)).Select(Function(x) x.ToString("X2")))
                    Dim tb = String.Join(" ", b.Skip(s).Take(Math.Min(len, 8)).Select(Function(x) x.ToString("X2")))
                    lines.Add($"0x{s:X6} - 0x{i - 1:X6}  ({len} ไบต์)   A: {ta}{If(len > 8, " ...", "")}   B: {tb}{If(len > 8, " ...", "")}")
                End If
            Else
                i += 1
            End If
        End While
        sb.AppendLine($"ต่างกัน {diffBytes:N0} ไบต์ ใน {ranges:N0} ช่วง" & If(diffBytes = 0, "  → ไฟล์ตรงกันทุกไบต์ ✔", ""))
        sb.AppendLine(New String("-"c, 70))
        For Each l In lines : sb.AppendLine(l) : Next
        If ranges > 300 Then sb.AppendLine($"... แสดง 300 ช่วงแรก จากทั้งหมด {ranges}")
        txtCmpOut.Text = sb.ToString()
    End Sub

    ' ===================================================== 3) Hex / Checksum
    Private txtHexCk As TextBox = DarkText("", 90)
    Private txtHexCkVal As TextBox = DarkText("", 60)
    Private txtEdOff As TextBox = DarkText("", 90)
    Private txtEdVal As TextBox = DarkText("", 60)
    Private lblCkPreview As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(10, 15, 0, 0), .Text = ""}

    Private Function ParseOff(t As String) As Integer
        Dim x = t.Trim().Replace("0x", "").Replace("0X", "")
        If x = "" Then Return -1
        Try
            Return Convert.ToInt32(x, 16)
        Catch
            Return -1
        End Try
    End Function

    ' ค่าที่ต้องใส่ที่ตำแหน่ง off เพื่อให้ผลรวมทั้งไฟล์ mod 256 = 0
    Private Function NeededCk(off As Integer) As Integer
        Dim sum = HondaKLine.FileSum(hexData)
        Return ((256 - ((sum - hexData(off) + 256) And &HFF)) And &HFF)
    End Function

    Private Sub UpdateCkPreview()
        If hexData Is Nothing Then lblCkPreview.Text = "" : Return
        Dim off = ParseOff(txtHexCk.Text)
        If off < 0 OrElse off >= hexData.Length Then lblCkPreview.Text = "ใส่ตำแหน่ง checksum (hex) เพื่อดูค่าที่ต้องใช้" : Return
        lblCkPreview.Text = $"ตอนนี้ = {hexData(off):X2}   ค่าที่ถูกต้อง = {NeededCk(off):X2}"
    End Sub

    Private Sub HexMsg(msg As String)
        Log(msg)
        UpdateHexInfo()
        ShowHexPage()
        UpdateCkPreview()
    End Sub

    Private Sub SaveHexFile(overwrite As Boolean)
        If hexData Is Nothing OrElse hexPath = "" Then Return
        Dim target = hexPath
        If overwrite Then
            If Not File.Exists(hexPath & ".orig") AndAlso File.Exists(hexPath) Then File.Copy(hexPath, hexPath & ".orig")
        Else
            target = Path.Combine(libDir, Path.GetFileNameWithoutExtension(hexPath) & $"_edit_{DateTime.Now:HHmmss}.bin")
        End If
        File.WriteAllBytes(target, hexData)
        hexPath = target
        Log("บันทึกไฟล์: " & target)
        RefreshLibrary(Path.GetFileName(target))
        UpdateHexInfo()
    End Sub

    Private Function BuildToolHex() As Control
        Dim root = MakeGrid({100}, {34, 66})
        root.BackColor = Theme.PanelC
        Dim bOpen As New NeonButton With {.Text = "เปิดไฟล์...", .Width = 130, .Height = 40, .BackColor = Theme.PanelC}
        Dim bLib As New NeonButton With {.Text = "ใช้ไฟล์ที่เลือกในคลัง", .Width = 210, .Height = 40, .BackColor = Theme.PanelC}
        Dim bPrev As New NeonButton With {.Text = "◀", .Width = 54, .Height = 40, .BackColor = Theme.PanelC}
        Dim bNext As New NeonButton With {.Text = "▶", .Width = 54, .Height = 40, .BackColor = Theme.PanelC}
        Dim bGo As New NeonButton With {.Text = "ไปที่", .Width = 70, .Height = 40, .BackColor = Theme.PanelC}
        Dim bAuto As New NeonButton With {.Text = "แก้ Checksum AUTO", .Width = 200, .Height = 40, .Selected = True}
        Dim bManual As New NeonButton With {.Text = "ใส่ค่าเอง", .Width = 120, .Height = 40, .BackColor = Theme.PanelC}
        Dim bEdit As New NeonButton With {.Text = "แก้ไบต์", .Width = 110, .Height = 40, .BackColor = Theme.PanelC}
        Dim bSaveNew As New NeonButton With {.Text = "💾 บันทึกเป็นไฟล์ใหม่", .Width = 220, .Height = 40, .BackColor = Theme.PanelC}
        Dim bSaveOver As New NeonButton With {.Text = "บันทึกทับ", .Width = 120, .Height = 40, .BackColor = Theme.PanelC, .Glow = Theme.Warn}
        Dim top As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .FlowDirection = FlowDirection.TopDown, .WrapContents = False, .BackColor = Theme.PanelC, .AutoScroll = True}
        top.Controls.Add(FlowRow(bOpen, bLib, bPrev, bNext, SmallLbl("offset (hex)"), txtGoto, bGo))
        top.Controls.Add(lblHexInfo)
        top.Controls.Add(FlowRow(SmallLbl("ตำแหน่ง Checksum (hex)"), txtHexCk, bAuto, SmallLbl("ค่าเอง (hex)"), txtHexCkVal, bManual, lblCkPreview))
        top.Controls.Add(FlowRow(SmallLbl("แก้ไบต์: ตำแหน่ง (hex)"), txtEdOff, SmallLbl("ค่าใหม่ (hex)"), txtEdVal, bEdit, bSaveNew, bSaveOver))
        root.Controls.Add(top)
        root.Controls.Add(txtHex)
        AddHandler bOpen.Click, Sub()
                                    Dim f = PickBin() : If f IsNot Nothing Then LoadHex(f)
                                End Sub
        AddHandler bLib.Click, Sub()
                                   Dim f = SelectedLibFile()
                                   If f Is Nothing Then MessageBox.Show(Me, "เลือกไฟล์ในแท็บ ดูดไฟล์/อัดไฟล์ ก่อน") Else LoadHex(f)
                               End Sub
        AddHandler bPrev.Click, Sub()
                                    hexPage = Math.Max(0, hexPage - 1) : ShowHexPage()
                                End Sub
        AddHandler bNext.Click, Sub()
                                    hexPage += 1 : ShowHexPage()
                                End Sub
        AddHandler bGo.Click, Sub()
                                  Dim o = ParseOff(txtGoto.Text)
                                  If o >= 0 Then hexPage = o \ HexPageSize : ShowHexPage()
                              End Sub
        AddHandler txtHexCk.TextChanged, Sub() UpdateCkPreview()
        AddHandler bAuto.Click, Sub()
                                    If hexData Is Nothing Then MessageBox.Show(Me, "เปิดไฟล์ก่อน") : Return
                                    Dim off = ParseOff(txtHexCk.Text)
                                    If off < 0 Then off = GetChecksumOffset(hexData.Length)
                                    If off < 0 OrElse off >= hexData.Length Then
                                        MessageBox.Show(Me, "ใส่ตำแหน่ง Checksum (hex) ของ ECU รุ่นนี้ก่อน (ดูจากตารางรุ่นใน PROTOCOLS_TH.md)") : Return
                                    End If
                                    Dim old = hexData(off)
                                    HondaKLine.FixChecksum(hexData, off)
                                    txtCkOffset.Text = off.ToString("X")
                                    HexMsg($"แก้ checksum AUTO ที่ 0x{off:X}: {old:X2} -> {hexData(off):X2}  (ผลรวม 0x{HondaKLine.FileSum(hexData):X2}) — ยังไม่ได้บันทึกไฟล์")
                                End Sub
        AddHandler bManual.Click, Sub()
                                      If hexData Is Nothing Then MessageBox.Show(Me, "เปิดไฟล์ก่อน") : Return
                                      Dim off = ParseOff(txtHexCk.Text), v = ParseOff(txtHexCkVal.Text)
                                      If off < 0 OrElse off >= hexData.Length OrElse v < 0 OrElse v > 255 Then
                                          MessageBox.Show(Me, "ใส่ตำแหน่ง และค่า (00-FF) เป็น hex ให้ถูกต้อง") : Return
                                      End If
                                      Dim old = hexData(off)
                                      hexData(off) = CByte(v)
                                      HexMsg($"ใส่ checksum เองที่ 0x{off:X}: {old:X2} -> {v:X2}  (ผลรวม 0x{HondaKLine.FileSum(hexData):X2}) — ยังไม่ได้บันทึกไฟล์")
                                  End Sub
        AddHandler bEdit.Click, Sub()
                                    If hexData Is Nothing Then MessageBox.Show(Me, "เปิดไฟล์ก่อน") : Return
                                    Dim off = ParseOff(txtEdOff.Text), v = ParseOff(txtEdVal.Text)
                                    If off < 0 OrElse off >= hexData.Length OrElse v < 0 OrElse v > 255 Then
                                        MessageBox.Show(Me, "ใส่ตำแหน่ง และค่า (00-FF) เป็น hex ให้ถูกต้อง") : Return
                                    End If
                                    Dim old = hexData(off)
                                    hexData(off) = CByte(v)
                                    hexPage = off \ HexPageSize
                                    HexMsg($"แก้ไบต์ 0x{off:X}: {old:X2} -> {v:X2} — ยังไม่ได้บันทึกไฟล์ (อย่าลืมแก้ Checksum)")
                                End Sub
        AddHandler bSaveNew.Click, Sub() SaveHexFile(False)
        AddHandler bSaveOver.Click, Sub()
                                        If hexData Is Nothing Then Return
                                        If MessageBox.Show(Me, "บันทึกทับไฟล์เดิม? (เก็บต้นฉบับไว้เป็น .orig ให้)", "บันทึกทับ", MessageBoxButtons.YesNo) = DialogResult.Yes Then SaveHexFile(True)
                                    End Sub
        Return root
    End Function

    Private Sub LoadHex(path As String)
        hexPath = path
        hexData = File.ReadAllBytes(path)
        hexPage = 0
        UpdateHexInfo()
        ShowHexPage()
        UpdateCkPreview()
    End Sub

    Private Sub UpdateHexInfo()
        If hexData Is Nothing Then Return
        Dim path = hexPath
        Dim s = HondaKLine.FileSum(hexData)
        Dim md5 = String.Concat(System.Security.Cryptography.MD5.Create().ComputeHash(hexData).Select(Function(x) x.ToString("x2")))
        lblHexInfo.Text = $"{System.IO.Path.GetFileName(path)}  ·  {hexData.Length:N0} ไบต์ ({hexData.Length / 1024.0:0.#} KB)  ·  ผลรวม 8-bit = 0x{s:X2} " &
                          If(s = 0, "(checksum ผ่าน ✔)", "(ยังไม่ผ่าน)") & $"  ·  CRC32 = {Crc32(hexData):X8}  ·  MD5 = {md5}"
        lblHexInfo.ForeColor = If(s = 0, Theme.Good, Theme.Warn)
    End Sub

    Private Sub ShowHexPage()
        If hexData Is Nothing Then Return
        Dim pageCount = (hexData.Length + HexPageSize - 1) \ HexPageSize
        If hexPage >= pageCount Then hexPage = pageCount - 1
        Dim start = hexPage * HexPageSize
        Dim sb As New StringBuilder()
        sb.AppendLine($"หน้า {hexPage + 1}/{pageCount}   (0x{start:X6})")
        For off = start To Math.Min(hexData.Length, start + HexPageSize) - 1 Step 16
            sb.Append(off.ToString("X6")).Append("  ")
            Dim asc As New StringBuilder()
            For j = 0 To 15
                If off + j < hexData.Length Then
                    Dim v = hexData(off + j)
                    sb.Append(v.ToString("X2")).Append(" ")
                    asc.Append(If(v >= 32 AndAlso v < 127, ChrW(v), "."c))
                Else
                    sb.Append("   ")
                End If
                If j = 7 Then sb.Append(" ")
            Next
            sb.Append(" ").AppendLine(asc.ToString())
        Next
        txtHex.Text = sb.ToString()
    End Sub

    Private Shared Function Crc32(data As Byte()) As UInteger
        Dim crc As UInteger = &HFFFFFFFFUI
        For Each b In data
            crc = crc Xor b
            For k = 0 To 7
                If (crc And 1UI) <> 0 Then
                    crc = (crc >> 1) Xor &HEDB88320UI
                Else
                    crc = crc >> 1
                End If
            Next
        Next
        Return Not crc
    End Function

    ' ===================================================== 5) เมนูไฟล์ / โปรแกรม
    Private Function BuildToolFile() As Control
        Dim defs = New Object()() {
            New Object() {"📂 เปิดไฟล์ในหน้าจูน", CType(AddressOf OnMenuOpen, EventHandler)},
            New Object() {"📁 เปิดโฟลเดอร์คลังไฟล์", CType(Sub(s, e) System.Diagnostics.Process.Start("explorer.exe", libDir), EventHandler)},
            New Object() {"➕ เพิ่มรหัสเครื่อง (ECM ID → รุ่น)", CType(AddressOf OnAddModel, EventHandler)},
            New Object() {"🆕 สร้างไฟล์เปล่า (0xFF)", CType(AddressOf OnCreateBlank, EventHandler)},
            New Object() {"🔄 รีสตาร์ทโปรแกรม", CType(Sub(s, e) Application.Restart(), EventHandler)},
            New Object() {"⏻ ออกจากโปรแกรม", CType(Sub(s, e) Close(), EventHandler)}}
        Dim fl As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .FlowDirection = FlowDirection.TopDown, .WrapContents = False,
                                            .BackColor = Theme.PanelC, .Padding = New Padding(6)}
        For Each d In defs
            Dim b As New NeonButton With {.Text = CStr(d(0)), .Width = 380, .Height = 48, .BackColor = Theme.PanelC}
            AddHandler b.Click, CType(d(1), EventHandler)
            fl.Controls.Add(b)
        Next
        fl.Controls.Add(New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .MaximumSize = New Size(700, 0), .Margin = New Padding(6, 14, 0, 0),
                                        .Text = "ธีม/สีโปรแกรม ตั้งได้ในหน้า ⚙ ตั้งค่า · ประวัติการอัดไฟล์ดูได้ในไฟล์ write_history.txt ข้างโปรแกรม"})
        Return fl
    End Function

    Private Sub OnMenuOpen(sender As Object, e As EventArgs)
        Dim f = PickBin()
        If f IsNot Nothing Then OpenBin(f)
    End Sub

    Private Sub OnAddModel(sender As Object, e As EventArgs)
        Dim id = Microsoft.VisualBasic.Interaction.InputBox("ECM ID 10 ตัวอักษร (ดูจากปุ่ม อ่านข้อมูล ECU)", "เพิ่มรหัสเครื่อง", ecuModelKey).Trim().ToUpper()
        If id.Length < 6 Then Return
        Dim part = Microsoft.VisualBasic.Interaction.InputBox("Part Code เช่น K1B-T61", "เพิ่มรหัสเครื่อง", "").Trim()
        Dim model = Microsoft.VisualBasic.Interaction.InputBox("ชื่อรุ่นรถ เช่น Forza 350", "เพิ่มรหัสเครื่อง", "").Trim()
        If model = "" Then Return
        EcmDb(id) = New String() {part, model}
        ResetIdentify()
        Try
            File.AppendAllText(Path.Combine(Application.StartupPath, "ecudb.csv"), $"{id},{part},{model}{vbCrLf}")
            Log($"เพิ่มรหัสเครื่อง {id} = {model}")
        Catch ex As Exception
            MessageBox.Show(Me, "บันทึก ecudb.csv ไม่ได้: " & ex.Message)
        End Try
    End Sub

    Private Sub OnCreateBlank(sender As Object, e As EventArgs)
        Dim s = Microsoft.VisualBasic.Interaction.InputBox("ขนาดไฟล์ (KB): 48, 64, 256, 512, 768, 1024", "สร้างไฟล์เปล่า", "64")
        Dim kb As Integer
        If Not Integer.TryParse(s, kb) OrElse kb <= 0 OrElse kb > 4096 Then Return
        Dim data(kb * 1024 - 1) As Byte
        For i = 0 To data.Length - 1 : data(i) = &HFF : Next
        Dim p = Path.Combine(libDir, $"BLANK_{kb}KB_{DateTime.Now:HHmmss}.bin")
        File.WriteAllBytes(p, data)
        RefreshLibrary(Path.GetFileName(p))
        Log("สร้างไฟล์เปล่า " & p)
    End Sub

    ' ===================================================== 4) บันทึก Log CSV
    Private Function BuildToolLog() As Control
        Dim bOpen As New NeonButton With {.Text = "📁 เปิดโฟลเดอร์ Log", .Width = 220, .Height = 46, .BackColor = Theme.PanelC}
        Dim note As New Label With {.AutoSize = True, .ForeColor = Theme.DimC,
                                    .Text = "บันทึกค่าสด (RPM, TPS, อุณหภูมิ, AFR ฯลฯ) ลงไฟล์ .csv เปิดดูใน Excel ได้ · ต้องเชื่อมต่อ ECU ก่อน"}
        Dim fl = VBox(New Label With {.Text = "บันทึกค่าสดจาก ECU", .AutoSize = True, .Font = Theme.UiFont(12, True), .ForeColor = Theme.TextC},
                      note, FlowRow(btnLogRec, bOpen), lblRec)
        AddHandler btnLogRec.Click, AddressOf OnRecToggle
        AddHandler bOpen.Click, Sub()
                                    Dim d = Path.Combine(Application.StartupPath, "Logs")
                                    Directory.CreateDirectory(d)
                                    System.Diagnostics.Process.Start("explorer.exe", d)
                                End Sub
        Return fl
    End Function

    Private Sub OnRecToggle(sender As Object, e As EventArgs)
        If rec IsNot Nothing Then
            rec.Close() : rec = Nothing
            btnLogRec.Text = "● เริ่มบันทึก" : btnLogRec.Selected = False : btnLogRec.Invalidate()
            lblRec.Text = $"หยุดแล้ว — {recCount} แถว → {recPath}"
            lblRec.ForeColor = Theme.Good
            Return
        End If
        If Not demoOn AndAlso Not connected Then
            MessageBox.Show(Me, "เชื่อมต่อ ECU ก่อน") : Return
        End If
        Dim d = Path.Combine(Application.StartupPath, "Logs")
        Directory.CreateDirectory(d)
        recPath = Path.Combine(d, $"log_{DateTime.Now:yyyyMMdd_HHmmss}.csv")
        rec = New StreamWriter(recPath, False, New UTF8Encoding(True))
        rec.WriteLine("Time,RPM,TPS,ECT,IAT,MAP,Batt,Speed,Inj,Ign,O2,EOT,AFR")
        recCount = 0
        btnLogRec.Text = "■ หยุดบันทึก" : btnLogRec.Selected = True : btnLogRec.Invalidate()
        lblRec.ForeColor = Theme.Bad
    End Sub

    Private Sub OnRecTick(sender As Object, e As EventArgs)
        If rec Is Nothing Then Return
        Dim L = CurrentData()
        If L Is Nothing Then Return
        Dim ci = System.Globalization.CultureInfo.InvariantCulture
        Dim afr = If(Double.IsNaN(L.Afr), "", L.Afr.ToString("0.00", ci))
        rec.WriteLine(String.Join(",", DateTime.Now.ToString("HH:mm:ss.fff"), L.Rpm.ToString("0", ci), L.Tps.ToString("0.0", ci),
                                  L.Ect.ToString("0.0", ci), L.Iat.ToString("0.0", ci), L.Map.ToString("0.0", ci), L.Batt.ToString("0.0", ci),
                                  L.Speed.ToString("0", ci), L.Inj.ToString("0.00", ci), L.Ign.ToString("0.0", ci), L.O2.ToString("0.00", ci),
                                  L.Eot.ToString("0.0", ci), afr))
        recCount += 1
        lblRec.Text = $"● กำลังบันทึก… {recCount} แถว"
    End Sub

    ' ===================================================== 6) ตารางรุ่น / Part / Checksum (จากโอเพนซอร์ส HondaECU)
    Private txtDbFind As TextBox = DarkText("", 320)
    Private lblDbCount As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(10, 15, 0, 0), .Text = ""}
    Private btnDbUse As New NeonButton With {.Text = "ใช้ค่าแถวที่เลือก", .Width = 210, .Height = 42, .Selected = True}
    Private btnDbClear As New NeonButton With {.Text = "ล้างค่าที่ตั้งเอง (กลับเป็นอัตโนมัติ)", .Width = 330, .Height = 42, .BackColor = Theme.PanelC}
    Private dgvDb As New DataGridView

    Private Shared Function HexShow(v As Integer) As String
        Return If(v < 0, "", "0x" & v.ToString("X"))
    End Function

    Private Function BuildToolDb() As Control
        Dim root = MakeGrid({100}, {13, 75, 12})
        root.BackColor = Theme.PanelC
        root.Controls.Add(FlowRow(SmallLbl("ค้นหา (รุ่น / Part / ECM ID)"), txtDbFind, btnDbUse, btnDbClear, lblDbCount))

        With dgvDb
            .Dock = DockStyle.Fill
            .AllowUserToAddRows = False
            .AllowUserToDeleteRows = False
            .AllowUserToResizeRows = False
            .ReadOnly = True
            .RowHeadersVisible = False
            .MultiSelect = False
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            .BackgroundColor = Theme.PanelC
            .BorderStyle = BorderStyle.None
            .GridColor = Color.FromArgb(30, 44, 70)
            .EnableHeadersVisualStyles = False
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            .ColumnHeadersHeight = 34
            .ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(18, 30, 54)
            .ColumnHeadersDefaultCellStyle.ForeColor = Theme.Accent2
            .ColumnHeadersDefaultCellStyle.Font = Theme.UiFont(10, True)
            .DefaultCellStyle.BackColor = Theme.PanelC
            .DefaultCellStyle.ForeColor = Theme.TextC
            .DefaultCellStyle.Font = Theme.UiFont(10)
            .DefaultCellStyle.SelectionBackColor = Color.FromArgb(0, 90, 120)
            .DefaultCellStyle.SelectionForeColor = Color.White
            .RowTemplate.Height = 28
        End With
        Dim heads = New String() {"ECM ID", "รุ่น", "ปี", "Part Code", "Checksum @", "เริ่มเขียน", "ROM KB", "ที่มา"}
        Dim wts = New Single() {15, 22, 9, 17, 11, 10, 7, 11}
        For i = 0 To heads.Length - 1
            Dim ci = dgvDb.Columns.Add("c" & i, heads(i))
            dgvDb.Columns(ci).FillWeight = wts(i)
        Next
        root.Controls.Add(dgvDb)

        root.Controls.Add(New Label With {.Dock = DockStyle.Fill, .ForeColor = Theme.DimC, .Padding = New Padding(10, 8, 10, 0),
                          .Text = "ที่มา: ตาราง ECM_IDs (ecmids.py) และตาราง Checksums (README) ของโอเพนซอร์ส HondaECU — Checksum @ = ตำแหน่งไบต์ checksum ในไฟล์ (ผลรวมทั้งไฟล์ต้องเป็น 0), " &
                                  "เริ่มเขียน = ตำแหน่งเริ่มเขียนแฟลช (ว่าง = โปรแกรมหาให้เอง), ว่าง = ซอร์สไม่ได้ระบุ · เพิ่ม/แก้รุ่นเองได้ที่ ecudb.csv หรือ เมนูไฟล์ → เพิ่มรหัสเครื่อง · " &
                                  "โปรแกรมรู้จักรุ่นจากไฟล์เองอัตโนมัติ ปุ่ม 'ใช้ค่าแถวที่เลือก' ใช้เฉพาะเมื่ออยากบังคับตำแหน่งเอง"})

        AddHandler txtDbFind.TextChanged, Sub() FillDb()
        AddHandler btnDbUse.Click, AddressOf OnDbUse
        AddHandler btnDbClear.Click, AddressOf OnDbClear
        AddHandler dgvDb.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then OnDbUse(s, EventArgs.Empty)
        AddHandler dgvDb.VisibleChanged, Sub()
                                             If dgvDb.Visible Then FillDb()
                                         End Sub
        FillDb()
        Return root
    End Function

    ' แถวทั้งหมดของตาราง: รหัสที่ผู้ใช้/ร้านเพิ่มเอง (ที่ไม่อยู่ในตารางในตัว) ก่อน แล้วตามด้วยตารางในตัวทั้งหมด (ค่าที่ใช้งานจริง)
    Private Function DbAllRows() As List(Of String())
        Dim l As New List(Of String())
        Dim builtin As New HashSet(Of String)
        For Each r In EcuDatabase.Rows
            If r.Key <> "" Then builtin.Add(r.Key)
        Next
        For Each kv In EcmDb
            If builtin.Contains(kv.Key) Then Continue For
            l.Add(New String() {kv.Key, EcmField(kv.Value, 1), "", EcmField(kv.Value, 0), HexShow(EcmHex(kv.Value, 2)), HexShow(EcmHex(kv.Value, 3)), "", "ร้าน/ผู้ใช้"})
        Next
        For Each r In EcuDatabase.Rows
            Dim part = r.Part, ck = r.Checksum, st = r.StartOffset
            Dim v As String() = Nothing
            If r.Key <> "" AndAlso EcmDb.TryGetValue(r.Key, v) Then
                part = EcmField(v, 0) : ck = EcmHex(v, 2) : st = EcmHex(v, 3)
            End If
            l.Add(New String() {If(r.Key = "", "—", r.Key), r.Model, r.Year, part, HexShow(ck), HexShow(st),
                                If(r.RomKB > 0, r.RomKB.ToString(), ""), r.Source})
        Next
        Return l
    End Function

    Private Sub FillDb()
        Dim q = txtDbFind.Text.Trim().ToLower()
        dgvDb.Rows.Clear()
        Dim n = 0
        For Each r In DbAllRows()
            If q <> "" AndAlso Not String.Join(" ", r).ToLower().Contains(q) Then Continue For
            dgvDb.Rows.Add(r.Cast(Of Object)().ToArray())
            n += 1
        Next
        lblDbCount.Text = $"{n} รายการ"
    End Sub

    Private Sub OnDbUse(sender As Object, e As EventArgs)
        If dgvDb.CurrentRow Is Nothing Then MessageBox.Show(Me, "เลือกแถวในตารางก่อน") : Return
        Dim c = dgvDb.CurrentRow.Cells
        Dim ckTxt = Convert.ToString(c(4).Value).Replace("0x", "")
        Dim stTxt = Convert.ToString(c(5).Value).Replace("0x", "")
        Dim what = $"{c(1).Value} {c(2).Value}   Part {c(3).Value}"
        If (ckTxt = "" OrElse ckTxt = "0") AndAlso stTxt = "" Then
            MessageBox.Show(Me, what & vbCrLf & "แถวนี้ไม่มีตำแหน่ง Checksum ที่แก้ได้ และไม่ได้ระบุตำแหน่งเริ่มเขียน — ไม่มีอะไรให้ตั้ง", "ตารางรุ่น") : Return
        End If
        Dim msg = what & vbCrLf & vbCrLf & "จะตั้งค่า (ใช้กับทุกไฟล์ จนกว่าจะกด 'ล้างค่าที่ตั้งเอง'):" & vbCrLf &
                  If(ckTxt <> "" AndAlso ckTxt <> "0", $"  • ตำแหน่ง Checksum = 0x{ckTxt}" & vbCrLf, "") &
                  If(stTxt <> "", $"  • ตำแหน่งเริ่มเขียน = 0x{stTxt}" & vbCrLf, "") & vbCrLf & "ตั้งไหม?"
        If MessageBox.Show(Me, msg, "ตารางรุ่น", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
        If ckTxt <> "" AndAlso ckTxt <> "0" Then txtCkOffset.Text = ckTxt
        If stTxt <> "" Then txtStart.Text = stTxt
        Log($"ตั้งค่าจากตารางรุ่น: {what}  Checksum={If(ckTxt = "", "-", "0x" & ckTxt)}  เริ่มเขียน={If(stTxt = "", "-", "0x" & stTxt)}")
        If lstWrite.SelectedItem IsNot Nothing Then RefreshFileCard()
    End Sub

    Private Sub OnDbClear(sender As Object, e As EventArgs)
        txtCkOffset.Text = ""
        txtStart.Text = "auto"
        Log("ล้างตำแหน่ง Checksum / เริ่มเขียนที่ตั้งเอง — กลับเป็นโหมดอัตโนมัติ")
        If lstWrite.SelectedItem IsNot Nothing Then RefreshFileCard()
    End Sub
End Class
