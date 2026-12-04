' ============================================================================
'  MainForm.Common.vb  -  ส่วนที่ใช้ร่วมกันของหน้า ดูดไฟล์ / อัดไฟล์ / เครื่องมือ
'  คลังไฟล์, แถบความคืบหน้า + Log ด้านล่าง, RunOp (รันงาน ECU เบื้องหลัง)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private lstRead As New ListBox
    Private libSumCache As New Dictionary(Of String, String)
    Private lstWrite As New ListBox

    ' ความคืบหน้า + Log (แถบล่างร่วมกัน)
    Private lblProgTitle As New Label With {.AutoSize = True, .Font = Theme.UiFont(11, True), .ForeColor = Theme.TextC, .Text = "พร้อม"}
    Private prg As New NeonProgress With {.Dock = DockStyle.Fill, .Text = "0.00 / 0 KB"}
    Private lblTimer As New Label With {.Dock = DockStyle.Right, .Width = 110, .TextAlign = ContentAlignment.MiddleRight,
                                        .Font = Theme.NumFont(20), .ForeColor = Theme.TextC, .Text = "00:00"}
    Private opClock As New System.Diagnostics.Stopwatch()
    Private spdClock As New System.Diagnostics.Stopwatch()
    Private spdLastBytes As Integer = 0
    Private spdKBs As Double = 0
    Private txtLog As New TextBox With {.Multiline = True, .ScrollBars = ScrollBars.Vertical, .ReadOnly = True,
                                        .BorderStyle = BorderStyle.None, .Font = New Font("Consolas", 9.5F),
                                        .BackColor = Theme.PanelC, .ForeColor = Theme.Accent2}
    Private bottomFrame As NeonFrame

    ' หลอด % สถานะ ดูด/อัด บนการ์ดหน้า FLASH (ใช้ข้อมูลชุดเดียวกับแถบล่าง)
    Private readBar As New OpProgress With {.Phase = "พร้อมดูดไฟล์", .Detail = "กด ⬇ ดูดไฟล์ ECU เพื่อเริ่ม"}
    Private writeBar As New OpProgress With {.Phase = "พร้อมอัดไฟล์", .Detail = "เลือกไฟล์ + ติ๊กเช็คลิสต์ แล้วกด ⬆ อัดไฟล์ ECU"}
    Private opKind As Integer = 0            ' 1 = ดูดไฟล์, 2 = อัดไฟล์, 0 = งานอื่น (ไม่ขึ้นหลอด)
    Private opEnded As Boolean = True
    Private opDone As Integer = 0
    Private opTotal As Integer = 0
    Private opPhase As String = ""
    Private opPhaseColor As Color = Theme.DimC
    Private btnCancel As New NeonButton With {.Text = "ยกเลิก", .Width = 110, .Enabled = False, .Glow = Theme.Warn}

    ' ข้อมูล ECU ที่อ่านได้ล่าสุด (แสดงทั้งหน้าดูดไฟล์/อัดไฟล์)
    Private ecuInfoLabels As New List(Of Label)
    Private ecuInfoText As String = "ยังไม่ได้อ่านข้อมูล ECU"
    Private ecuModelKey As String = ""
    Private detectedModel As String = ""
    Private Function AutoModelName() As String
        Dim m = If(detectedModel <> "", detectedModel, If(ecuModelKey <> "", "ECM_" & ecuModelKey, "HONDA"))
        Return m.Replace(" ", "_").Replace("/", "-")
    End Function

    ' ตารางเทียบ ECM ID -> รุ่นรถ/Part Code/Checksum/ตำแหน่งเริ่มเขียน
    '   ค่าในตัว = ตารางเต็มชุดจากโอเพนซอร์ส HondaECU (ดู EcuDatabase.vb) + รหัสของร้านด้านล่าง
    '   ผู้ใช้เพิ่ม/แก้เองได้ที่ไฟล์ ecudb.csv ข้างโปรแกรม (ทับค่าในตัวถ้า ECM ID ซ้ำ):
    '     ECMID,PART,รุ่น[,CHECKSUM hex[,เริ่มเขียน hex[,ECMIDaddr hex[,KEIHINaddr hex]]]]   (บรรทัดขึ้นต้น # = หมายเหตุ)
    '   ค่าในแต่ละแถว: 0=Part 1=รุ่น(ปี) 2=ตำแหน่ง Checksum 3=ตำแหน่งเริ่มเขียน 4=ECM ID addr 5=Keihin addr (hex ว่าง = ไม่ทราบ)
    Private Shared ReadOnly EcmDb As Dictionary(Of String, String()) = BuildEcmDb()

    Private Shared Function BuildEcmDb() As Dictionary(Of String, String())
        Dim d = EcuDatabase.ToEcmDictionary()
        ' รหัสของร้าน (ทับตารางในตัวถ้าซ้ำ)
        d("0101880D01") = New String() {"K03-H01", "Honda Wave 110i / Dream 110i (2013-2019)"}
        d("0105950D01") = New String() {"K2TG-T21", "Honda Lead 125 (2024-2025)"}
        d("0103120D01") = New String() {"K1AA-T01", "Honda Click 125i"}
        d("0104560D01") = New String() {"K0RG-T11", "Honda PCX 160"}
        Return d
    End Function

    ' ---- ตัวช่วยอ่านค่าจากแถวใน EcmDb
    Private Shared Function EcmField(v As String(), i As Integer) As String
        If v Is Nothing OrElse i >= v.Length OrElse v(i) Is Nothing Then Return ""
        Return v(i)
    End Function

    ' ค่า hex ของช่องที่ i เป็นตัวเลข (-1 = ว่าง/อ่านไม่ได้)
    Private Shared Function EcmHex(v As String(), i As Integer) As Integer
        Dim s = EcmField(v, i).Trim().Replace("0x", "").Replace("0X", "")
        If s = "" Then Return -1
        Try
            Return Convert.ToInt32(s, 16)
        Catch
            Return -1
        End Try
    End Function

    Private Shared Function NormHex(s As String) As String
        s = s.Trim().Replace("0x", "").Replace("0X", "").ToUpper()
        If s = "" Then Return ""
        For Each c In s
            If Not Uri.IsHexDigit(c) Then Return ""
        Next
        Return s
    End Function

    Private Shared Sub LoadEcuDbFile()
        Try
            Dim f = Path.Combine(Application.StartupPath, "ecudb.csv")
            If Not File.Exists(f) Then Return
            For Each ln In File.ReadAllLines(f)
                If ln.TrimStart().StartsWith("#") Then Continue For
                Dim p = ln.Split(","c)
                If p.Length < 3 Then Continue For
                Dim k = p(0).Trim().ToUpper()
                If k.Length < 6 OrElse NormHex(k) = "" Then Continue For
                Dim v(5) As String
                v(0) = p(1).Trim() : v(1) = p(2).Trim()
                For i = 2 To 5
                    v(i) = If(p.Length > i + 1, NormHex(p(i + 1)), "")
                Next
                EcmDb(k) = v
            Next
        Catch
        End Try
        ResetIdentify()
    End Sub

    ' ---- รู้จักรุ่นจากตัวไฟล์ BIN: หา ECM ID (ตรง หรือกลับบิต) ในไฟล์
    Private Shared ReadOnly identLock As New Object()
    Private Shared identData As Byte() = Nothing
    Private Shared identKey As String = ""
    Private Shared identRow As String() = Nothing

    Private Shared Sub ResetIdentify()
        SyncLock identLock
            identData = Nothing : identKey = "" : identRow = Nothing
        End SyncLock
    End Sub

    Private Shared Function HexAt(data As Byte(), i As Integer, inv As Boolean) As String
        Dim s(4) As String
        For j = 0 To 4
            Dim b As Integer = data(i + j)
            If inv Then b = b Xor &HFF
            s(j) = b.ToString("X2")
        Next
        Return String.Concat(s)
    End Function

    ' คืนแถวใน EcmDb ของรุ่นที่ไฟล์นี้ตรง (Nothing = ไม่รู้จัก) และรหัส ECM ที่เจอใน foundKey
    '   ลำดับ: 1) ดูที่ตำแหน่ง ecmidaddr ที่ตารางระบุ  2) สแกนทั้งไฟล์
    Private Shared Function IdentifyFile(data As Byte(), ByRef foundKey As String) As String()
        SyncLock identLock
            If Not Object.ReferenceEquals(data, identData) Then
                identData = data
                identRow = IdentifyScan(data, identKey)
            End If
            foundKey = identKey
            Return identRow
        End SyncLock
    End Function

    Private Shared Function IdentifyScan(data As Byte(), ByRef foundKey As String) As String()
        foundKey = ""
        If data Is Nothing OrElse data.Length < 8 Then Return Nothing
        ' 1) ตำแหน่งที่ตารางบอก (แม่นที่สุด)
        For Each kv In EcmDb
            If kv.Key.Length <> 10 Then Continue For
            Dim a = EcmHex(kv.Value, 4)
            If a < 0 OrElse a + 5 > data.Length Then Continue For
            If HexAt(data, a, False) = kv.Key OrElse HexAt(data, a, True) = kv.Key Then
                foundKey = kv.Key : Return kv.Value
            End If
        Next
        ' 2) สแกนทั้งไฟล์ (ดูเฉพาะตำแหน่งที่ไบต์แรกตรงกับไบต์แรกของรหัสใดรหัสหนึ่ง เพื่อให้เร็ว)
        Dim first(255) As Boolean
        For Each k In EcmDb.Keys
            If k.Length = 10 AndAlso NormHex(k) <> "" Then
                Dim b0 = Convert.ToInt32(k.Substring(0, 2), 16)
                first(b0) = True : first(b0 Xor &HFF) = True
            End If
        Next
        For i = 0 To data.Length - 5
            If Not first(data(i)) Then Continue For
            Dim v As String() = Nothing
            Dim k1 = HexAt(data, i, False)
            If EcmDb.TryGetValue(k1, v) Then foundKey = k1 : Return v
            Dim k2 = HexAt(data, i, True)
            If EcmDb.TryGetValue(k2, v) Then foundKey = k2 : Return v
        Next
        Return Nothing
    End Function

    Private Shared Function VBox(ParamArray ctls As Control()) As FlowLayoutPanel
        Dim f As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .FlowDirection = FlowDirection.TopDown, .WrapContents = False,
                                           .BackColor = Theme.PanelC, .AutoScroll = True}
        For Each c In ctls
            c.Margin = New Padding(2, 4, 2, 4)
            If TypeOf c Is CheckBox Then
                c.ForeColor = Theme.TextC : CType(c, CheckBox).AutoSize = True
            End If
            f.Controls.Add(c)
        Next
        Return f
    End Function

    Private Function MakeEcuInfoLabel() As Label
        Dim l As New Label With {.AutoSize = True, .Font = Theme.UiFont(12, True), .ForeColor = Theme.Accent2, .Text = ecuInfoText,
                                 .MaximumSize = New Size(700, 0)}
        ecuInfoLabels.Add(l)
        Return l
    End Function

    Private Sub SetEcuInfo(txt As String)
        ecuInfoText = txt
        For Each l In ecuInfoLabels : l.Text = txt : Next
    End Sub

    ' แถบล่าง: ความคืบหน้า + log (แสดงเฉพาะหน้าที่เกี่ยวกับ ECU)
    Private Sub BuildBottom()
        bottomFrame = New NeonFrame With {.Dock = DockStyle.Bottom, .Height = 190, .Padding = New Padding(22, 12, 22, 12), .Visible = False}
        Dim bT = MakeGrid({100}, {20, 26, 54})
        bT.BackColor = Theme.PanelC
        bT.Controls.Add(lblProgTitle)
        Dim pr As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.PanelC}
        pr.Controls.Add(prg)
        pr.Controls.Add(lblTimer)
        bT.Controls.Add(pr)
        txtLog.Dock = DockStyle.Fill
        bT.Controls.Add(txtLog)
        bottomFrame.Controls.Add(bT)
        AddHandler btnCancel.Click, Sub() If opCts IsNot Nothing Then opCts.Cancel()
        Dim t As New System.Windows.Forms.Timer With {.Interval = 250}
        AddHandler t.Tick, Sub()
                               If opClock.IsRunning Then
                                   lblTimer.Text = opClock.Elapsed.ToString("mm\:ss")
                                   PushOpBar()
                                   If opKind = 1 Then readBar.Invalidate() Else If opKind = 2 Then writeBar.Invalidate()
                               End If
                           End Sub
        t.Start()
    End Sub

    ' ================================================================= คลังไฟล์
    Private Function MakeLibraryFrame(title As String, lst As ListBox) As NeonFrame
        Dim fLib As New NeonFrame With {.Title = title, .Dock = DockStyle.Fill}
        With lst
            .Dock = DockStyle.Fill : .BackColor = Theme.PanelC : .ForeColor = Theme.TextC
            .BorderStyle = BorderStyle.None : .DrawMode = DrawMode.OwnerDrawFixed : .ItemHeight = 66 : .Font = Theme.UiFont(11)
        End With
        AddHandler lst.DrawItem, AddressOf OnDrawLibItem
        AddHandler lst.SelectedIndexChanged, Sub() RefreshFileCard()
        AddHandler lst.DoubleClick, Sub()
                                        Dim p = SelectedLibFile()
                                        If p IsNot Nothing Then OpenBin(p)
                                    End Sub
        Dim libBtns As New FlowLayoutPanel With {.Dock = DockStyle.Bottom, .Height = 54, .BackColor = Theme.PanelC}
        Dim btnPick As New NeonButton With {.Text = "+ เพิ่มไฟล์", .Width = 110, .Height = 44, .BackColor = Theme.PanelC}
        Dim btnOpenDir As New NeonButton With {.Text = "📁 โฟลเดอร์", .Width = 120, .Height = 44, .BackColor = Theme.PanelC}
        Dim btnDel As New NeonButton With {.Text = "ลบ", .Width = 64, .Height = 44, .Glow = Theme.Bad, .BackColor = Theme.PanelC}
        libBtns.Controls.AddRange(New Control() {btnPick, btnOpenDir, btnDel})
        fLib.Controls.Add(lst)
        fLib.Controls.Add(libBtns)
        AddHandler btnPick.Click, Sub()
                                      Using dlg As New OpenFileDialog With {.Filter = "ECU bin (*.bin;*.dat)|*.bin;*.dat|All files|*.*", .Multiselect = True}
                                          If dlg.ShowDialog(Me) = DialogResult.OK Then
                                              Dim last = ""
                                              For Each fn In dlg.FileNames
                                                  last = Path.GetFileNameWithoutExtension(fn) & ".bin"
                                                  Dim dest = Path.Combine(libDir, last)
                                                  If Not File.Exists(dest) Then File.Copy(fn, dest)
                                              Next
                                              RefreshLibrary(last)
                                          End If
                                      End Using
                                  End Sub
        AddHandler btnOpenDir.Click, Sub() System.Diagnostics.Process.Start("explorer.exe", libDir)
        AddHandler btnDel.Click, Sub()
                                     Dim p = SelectedLibFile()
                                     If p Is Nothing Then Return
                                     If MessageBox.Show(Me, $"ลบ {Path.GetFileName(p)} ออกจากคลัง?", "ลบไฟล์", MessageBoxButtons.YesNo) = DialogResult.Yes Then
                                         File.Delete(p) : RefreshLibrary()
                                     End If
                                 End Sub
        Return fLib
    End Function

    Private Sub RefreshLibrary(Optional selectName As String = Nothing)
        For Each lst In New ListBox() {lstRead, lstWrite}
            Dim cur = If(selectName, TryCast(lst.SelectedItem, String))
            lst.Items.Clear()
            For Each f In New DirectoryInfo(libDir).GetFiles("*.bin").OrderByDescending(Function(x) x.LastWriteTime)
                lst.Items.Add(f.Name)
            Next
            If cur IsNot Nothing AndAlso lst.Items.Contains(cur) Then lst.SelectedItem = cur
        Next
    End Sub

    Private Function SelectedLibFile() As String
        Dim lst = lstWrite
        Dim n = TryCast(lst.SelectedItem, String)
        If n Is Nothing Then n = TryCast(lstWrite.SelectedItem, String)
        If n Is Nothing Then n = TryCast(lstRead.SelectedItem, String)
        If n Is Nothing Then Return Nothing
        Return Path.Combine(libDir, n)
    End Function

    Private Sub OnDrawLibItem(sender As Object, e As DrawItemEventArgs)
        If e.Index < 0 Then Return
        Dim g = e.Graphics
        Theme.Smooth(g)
        Dim lb = CType(sender, ListBox)
        Dim name = lb.Items(e.Index).ToString()
        Dim fi As New FileInfo(Path.Combine(libDir, name))
        If Not fi.Exists Then Return
        Dim sel = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Using b As New SolidBrush(Theme.PanelC)
            g.FillRectangle(b, e.Bounds)
        End Using
        Dim r As New RectangleF(e.Bounds.X + 4, e.Bounds.Y + 4, e.Bounds.Width - 9, e.Bounds.Height - 8)
        Using b As New SolidBrush(If(sel, Color.FromArgb(15, 36, 71), Theme.ItemBg))
            Using p = Theme.RoundRect(r, 14)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 14, If(sel, Theme.Accent, Theme.LineC))
        ' เก็บผลรวมไว้ตามไฟล์+เวลาแก้ไข (เดิมอ่านไฟล์ทั้งก้อนซ้ำทุกครั้งที่วาดรายการ ทำให้หน้าจอกระตุก)
        Dim sumKey = fi.FullName & "|" & fi.Length & "|" & fi.LastWriteTimeUtc.Ticks
        Dim sumTxt As String = Nothing
        If Not libSumCache.TryGetValue(sumKey, sumTxt) Then
            sumTxt = ""
            Try
                sumTxt = $" · ผลรวม 0x{HondaKLine.FileSum(File.ReadAllBytes(fi.FullName)):X2}"
            Catch
            End Try
            If libSumCache.Count > 500 Then libSumCache.Clear()
            libSumCache(sumKey) = sumTxt
        End If
        TextRenderer.DrawText(g, "▣ " & Path.GetFileNameWithoutExtension(name), Theme.UiFont(11.5F, True),
                              New Point(CInt(r.X) + 10, CInt(r.Y) + 6), Theme.TextC)
        TextRenderer.DrawText(g, $"{fi.Length / 1024.0:0.0} KB · {fi.LastWriteTime:dd/MM/yy HH:mm}{sumTxt}",
                              Theme.UiFont(9.5F), New Point(CInt(r.X) + 28, CInt(r.Y) + 32), Theme.DimC)
    End Sub

    ' ตำแหน่งเริ่มตามขนาดแฟลช: ตารางรุ่น HondaECU ระบุไว้ 48 KB = 0x4000, 64 KB = 0x8000
    ' 32 KB / 56 KB ไม่มีในตาราง -> เดาแบบชิดท้ายพื้นที่ 64 KB (0x8000 / 0x2000) ถือเป็น "ค่าเดา" ต้องยืนยันก่อนเขียนจริง
    Private Shared Function SizeStartGuess(len As Integer) As Integer
        Select Case len
            Case 32 * 1024 : Return &H8000
            Case 48 * 1024 : Return &H4000
            Case 56 * 1024 : Return &H2000
            Case 64 * 1024 : Return &H8000
            Case Else : Return 0
        End Select
    End Function

    Private Function StartOffsetFor(len As Integer) As Integer
        Dim s = txtStart.Text.Trim().ToLower().Replace("0x", "")
        If s = "" OrElse s = "auto" Then Return SizeStartGuess(len)
        Try
            Return Convert.ToInt32(s, 16)
        Catch
            Return 0
        End Try
    End Function

    ' ที่มาของตำแหน่งเริ่มเขียนล่าสุดที่ StartOffsetFor(data) คืนให้ (ใช้โชว์/ขอยืนยันถ้าเป็นค่าเดา)
    Private offSrc As String = ""
    Private offGuessed As Boolean = False

    ' ตำแหน่งเริ่มที่บันทึกไว้ตอนดูดไฟล์ (บรรทัด "Start: 0x...." ในไฟล์ .txt ข้างไฟล์ .bin) — -1 = ไม่มี
    Private Shared Function SidecarStart(binPath As String) As Integer
        Try
            If String.IsNullOrEmpty(binPath) Then Return -1
            Dim t = Path.ChangeExtension(binPath, ".txt")
            If Not File.Exists(t) Then Return -1
            For Each ln In File.ReadAllLines(t)
                If ln.StartsWith("Start: 0x", StringComparison.OrdinalIgnoreCase) Then
                    Dim v = Convert.ToInt32(ln.Substring(9).Trim(), 16)
                    If v >= 0 AndAlso v Mod 16 = 0 Then Return v
                End If
            Next
        Catch
        End Try
        Return -1
    End Function

    ' หาตำแหน่งเริ่มเขียนจากตัวไฟล์เอง: 64 KB = 0x8000, ขนาดอื่น = ข้ามบล็อกว่าง (FF/00) ช่วงหัวไฟล์
    Private Function StartOffsetFor(data As Byte(), Optional binPath As String = Nothing) As Integer
        offGuessed = False
        Dim s = txtStart.Text.Trim().ToLower().Replace("0x", "")
        If s <> "" AndAlso s <> "auto" Then
            offSrc = "ผู้ใช้กำหนดเอง"
            Return StartOffsetFor(data.Length)
        End If
        ' 1) รู้จักรุ่นจากไฟล์ และตารางรุ่นระบุตำแหน่งเริ่มเขียนไว้ (เช่น MSX125 48 KB = 0x4000, 64 KB = 0x8000)
        Dim fk As String = ""
        Dim row = IdentifyFile(data, fk)
        If row IsNot Nothing Then
            Dim so = EcmHex(row, 3)
            If so >= 0 AndAlso so Mod 16 = 0 AndAlso so + data.Length <= 4 * 1024 * 1024 Then
                offSrc = "ตารางรุ่น"
                Return so
            End If
        End If
        ' 2) ตำแหน่งที่โปรแกรมใช้ดูดไฟล์นี้ออกมาจาก ECU จริง (จดไว้ในไฟล์ .txt ข้างไฟล์ .bin)
        Dim sc = SidecarStart(binPath)
        If sc >= 0 AndAlso sc + data.Length <= 4 * 1024 * 1024 Then
            offSrc = "ตำแหน่งที่ใช้ตอนดูดไฟล์นี้"
            Return sc
        End If
        ' 3) เดาจากขนาดไฟล์ (32/48/56/64 KB)
        If data.Length = 32 * 1024 OrElse data.Length = 48 * 1024 OrElse data.Length = 56 * 1024 OrElse data.Length = 64 * 1024 Then
            offSrc = "เดาจากขนาดไฟล์ " & (data.Length \ 1024) & " KB"
            offGuessed = (data.Length <> 48 * 1024 AndAlso data.Length <> 64 * 1024)
            Return SizeStartGuess(data.Length)
        End If
        ' 4) ขนาดอื่น = ข้ามบล็อกว่าง (FF/00) ช่วงหัวไฟล์
        offSrc = "เดาจากบล็อกว่างหัวไฟล์"
        offGuessed = True
        Dim blk = &H1000, i = 0
        While i + blk <= data.Length \ 2
            Dim f = data(i), allSame = (f = &HFF OrElse f = 0)
            If allSame Then
                For j = 1 To blk - 1
                    If data(i + j) <> f Then allSame = False : Exit For
                Next
            End If
            If Not allSame Then Exit While
            i += blk
        End While
        Return i
    End Function

    Private ckGuessed As Boolean
    Private ckNone As Boolean     ' ตารางรุ่นระบุว่า "ไม่มีไบต์ checksum ให้แก้" (ตำแหน่ง 0) — ไม่เดา ไม่แก้

    ' หาตำแหน่ง Checksum อัตโนมัติ: 1) ที่ผู้ใช้ใส่เอง 2) จากตารางรุ่น (รู้จักรุ่นจาก ECM ID ในไฟล์) 3) เดาจากไบต์ว่างท้ายไฟล์
    Private Function AutoChecksumOffset(data As Byte()) As Integer
        ckGuessed = False : ckNone = False
        Dim m = GetChecksumOffset(data.Length)
        If m >= 0 Then Return m
        Dim fk As String = ""
        Dim row = IdentifyFile(data, fk)
        If row IsNot Nothing Then
            Dim v = EcmHex(row, 2)
            If v > 0 AndAlso v < data.Length Then Return v
            ' ตารางบอกตำแหน่ง 0: HondaECU ไม่แก้ไบต์ที่ 0 ให้ (ตรวจผลรวมอย่างเดียว) — ไม่เดาตำแหน่งอื่นแทน
            If v = 0 Then ckNone = True : Return -1
        End If
        ckGuessed = True
        For i = data.Length - 1 To Math.Max(3, data.Length - 256) Step -1
            Dim f = data(i)
            If (f = &HFF OrElse f = 0) AndAlso data(i - 1) = f AndAlso data(i - 2) = f AndAlso data(i - 3) = f Then Return i
        Next
        ckGuessed = False
        Return -1
    End Function

    Private Sub SetProgress(done As Integer, total As Integer)
        If InvokeRequired Then
            BeginInvoke(New Action(Of Integer, Integer)(AddressOf SetProgress), done, total)
            Return
        End If
        If spdClock.Elapsed.TotalSeconds >= 0.5 Then
            spdKBs = (done - spdLastBytes) / 1024.0 / spdClock.Elapsed.TotalSeconds
            spdLastBytes = done : spdClock.Restart()
        End If
        opDone = done : opTotal = total
        If total > 0 Then
            prg.Value = done / CDbl(total)
            Dim eta = If(spdKBs > 0.1, TimeSpan.FromSeconds((total - done) / 1024.0 / spdKBs).ToString("mm\:ss"), "--:--")
            prg.Text = $"{done * 100L \ total}%   ·   {spdKBs:0.0} KB/s   ·   ETA {eta}"
            lblProgTitle.Text = $"{done / 1024.0:0.00} / {total / 1024.0:0} KB"
        Else
            prg.Value = (done Mod (256 * 1024)) / (256.0 * 1024)
            prg.Text = $"{done / 1024.0:0.00} KB   ·   {spdKBs:0.0} KB/s"
        End If
        prg.Invalidate()
        PushOpBar()
    End Sub

    Private Sub SetState(txt As String, c As Color)
        If InvokeRequired Then
            BeginInvoke(New Action(Of String, Color)(AddressOf SetState), txt, c) : Return
        End If
        lblProgTitle.Text = txt : lblProgTitle.ForeColor = c
        opPhase = txt : opPhaseColor = c
        ' ขั้นตอนใหม่ (ลบแฟลช/เขียน/ตรวจ) = เริ่มนับ % ใหม่ ; ผลสุดท้าย (สำเร็จ/ผิดพลาด/ยกเลิก) คง % เดิมไว้
        If opKind <> 0 AndAlso Not opEnded AndAlso c <> Theme.Good AndAlso c <> Theme.Bad Then opDone = 0 : opTotal = 0
        PushOpBar()
    End Sub

    ' อัปเดตหลอด % บนการ์ดดูด/อัด จากสถานะล่าสุด
    Private Sub PushOpBar()
        Dim bar As OpProgress = If(opKind = 1, readBar, If(opKind = 2, writeBar, Nothing))
        If bar Is Nothing Then Return
        Dim parts As New List(Of String)
        Dim pct As Double
        If opTotal > 1 Then
            pct = Math.Min(1.0, opDone / CDbl(opTotal))
            Dim eta = If(spdKBs > 0.1 AndAlso Not opEnded, TimeSpan.FromSeconds(Math.Max(0, (opTotal - opDone) / 1024.0 / spdKBs)).ToString("mm\:ss"), "")
            parts.Add($"{opDone / 1024.0:0.0} / {opTotal / 1024.0:0.0} KB")
            If Not opEnded AndAlso spdKBs > 0.05 Then parts.Add($"{spdKBs:0.0} KB/s")
            If eta <> "" Then parts.Add("เหลือ " & eta)
        ElseIf opTotal = 0 AndAlso opDone > 0 Then
            pct = -1                                  ' ยังไม่ทราบขนาดรวม (ดูด AUTO)
            parts.Add($"อ่านแล้ว {opDone / 1024.0:0.0} KB")
            If spdKBs > 0.05 Then parts.Add($"{spdKBs:0.0} KB/s")
        Else
            pct = 0
        End If
        If opPhaseColor = Theme.Good Then pct = 1.0
        If opClock.Elapsed.TotalSeconds >= 1 Then parts.Add("ใช้เวลา " & opClock.Elapsed.ToString("mm\:ss"))
        bar.Phase = If(opPhase = "", "กำลังทำงาน", opPhase)
        bar.PhaseColor = If(opPhaseColor = Theme.DimC, Theme.Accent2, opPhaseColor)
        bar.Percent = pct
        bar.Detail = String.Join("  ·  ", parts)
    End Sub

    Private Function GetChecksumOffset(len As Integer) As Integer
        Dim s = txtCkOffset.Text.Trim().Replace("0x", "").Replace("0X", "")
        If s = "" Then Return -1
        Try
            Dim v = Convert.ToInt32(s, 16)
            Return If(v < len, v, -1)
        Catch
            Return -1
        End Try
    End Function

    ' ============================================================= งาน ECU
    Private Async Sub RunOp(title As String, work As Action(Of CancellationToken))
        If busy Then Return
        If Not connected Then
            MessageBox.Show(Me, "ยังไม่ได้เชื่อมต่อ ECU — กด 'เชื่อมต่อ' ที่แถบด้านบนก่อน (ถ้าเชื่อมต่อไม่ได้ ดูข้อความใน Log ด้านล่าง)", "ECU") : Return
        End If
        busy = True
        SetOpButtons(False)
        StopLive()
        opCts = New CancellationTokenSource()
        Dim token = opCts.Token
        opKind = If(title.Contains("ดูด"), 1, If(title.Contains("เขียน") OrElse title.Contains("อัด"), 2, 0))
        opEnded = False
        opDone = 0 : opTotal = 0 : opPhase = "" : opPhaseColor = Theme.Accent2
        opClock.Restart()
        spdClock.Restart() : spdLastBytes = 0 : spdKBs = 0
        SetState(title & "...", Theme.Accent2)
        SetProgress(0, 1)
        Try
            Await Task.Run(Sub() work(token))
        Catch ex As OperationCanceledException
            Log("ยกเลิกแล้ว")
            opEnded = True
            SetState("ยกเลิกแล้ว", Theme.Warn)
        Catch ex As Exception
            Log("ผิดพลาด: " & ex.Message)
            opEnded = True
            SetState("ผิดพลาด: " & ex.Message, Theme.Bad)
        Finally
            opClock.Stop()
            opEnded = True
            PushOpBar()
            busy = False
            SetOpButtons(True)
            If connected Then StartLive()
        End Try
    End Sub

    Private Sub SetOpButtons(en As Boolean)
        For Each b In opButtons
            b.Enabled = en
        Next
        btnConnect.Enabled = en
        btnCancel.Enabled = Not en
        UpdateWriteEnabled()
    End Sub
    Private opButtons As New List(Of NeonButton)

    ' ขนาดแฟลชที่เลือก (ไบต์) — 0 = อัตโนมัติ
    Private Function SelectedSize() As Integer
        Dim t As String = ""
        Invoke(New MethodInvoker(Sub() t = Convert.ToString(cboSize.SelectedItem)))
        Dim n As Integer
        t = t.Trim()
        If t.EndsWith("KB", StringComparison.OrdinalIgnoreCase) AndAlso Integer.TryParse(t.Substring(0, t.Length - 2).Trim(), n) Then Return n * 1024
        Return 0
    End Function

    Private Sub OnFixClick(sender As Object, e As EventArgs)
        Dim p = SelectedLibFile()
        If p Is Nothing Then MessageBox.Show(Me, "เลือกไฟล์ในคลังก่อน") : Return
        Dim data = File.ReadAllBytes(p)
        If HondaKLine.FileSum(data) = 0 Then MessageBox.Show(Me, "Checksum ถูกต้องแล้ว") : Return
        Dim ck = GetChecksumOffset(data.Length)
        If ck < 0 Then
            Dim s = Microsoft.VisualBasic.Interaction.InputBox("ตำแหน่งไบต์ checksum (hex) ของ ECU รุ่นนี้" & vbCrLf & "(ใส่ครั้งเดียว จะจำไว้ในหน้า SETTING)", "แก้ Checksum", "0")
            If String.IsNullOrWhiteSpace(s) Then Return
            Try
                ck = Convert.ToInt32(s.Trim().Replace("0x", ""), 16)
                txtCkOffset.Text = ck.ToString("X")
            Catch
                MessageBox.Show(Me, "ตำแหน่งไม่ถูกต้อง") : Return
            End Try
        End If
        If ck >= data.Length Then MessageBox.Show(Me, "ตำแหน่งเกินขนาดไฟล์") : Return
        Dim old = data(ck)
        If Not File.Exists(p & ".orig") Then File.Copy(p, p & ".orig")
        HondaKLine.FixChecksum(data, ck)
        File.WriteAllBytes(p, data)
        Log($"แก้ checksum {Path.GetFileName(p)} ไบต์ 0x{ck:X}: {old:X2} -> {data(ck):X2}")
        RefreshLibrary(Path.GetFileName(p))
        RefreshFileCard()
    End Sub
End Class
