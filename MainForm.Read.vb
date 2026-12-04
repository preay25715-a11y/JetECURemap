' ============================================================================
'  MainForm.Read.vb  -  หน้า "ดูดไฟล์" (อ่านไฟล์จาก ECU มาเก็บเป็น .bin)
'  กดปุ่ม "ดูดไฟล์ ECU" ปุ่มเดียว: โปรแกรมต่อ ECU เอง (ถ้ายังไม่ได้ต่อ) -> อ่านรหัสกล่อง -> ดูดไฟล์ -> เก็บในคลัง
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Threading
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private txtReadName As TextBox = DarkText("", 300)
    Private chkDouble As New CheckBox With {.Text = "ดูด 2 รอบแล้วเทียบกัน (ช้าลง 2 เท่า)", .Checked = False}
    Private chkOpenTune As New CheckBox With {.Text = "เปิดไฟล์ในหน้า TUNE ทันทีหลังดูดเสร็จ", .Checked = False}
    Private lblReadModel As New Label With {.AutoSize = True, .Font = Theme.UiFont(18, True), .ForeColor = Theme.TextC, .Text = "ยังไม่ทราบรุ่น"}
    Private lblReadBatt As New Label With {.AutoSize = True, .Font = Theme.NumFont(14), .ForeColor = Theme.Good, .Text = "แบตเตอรี่: --"}
    Private btnReadId As New NeonButton With {.Text = "อ่านข้อมูลกล่องใหม่", .Width = 220, .Height = 52}
    Private btnReadGo As New NeonButton With {.Text = "⬇  ดูดไฟล์ ECU", .Width = 300, .Height = 64, .Primary = True}
    Private txtUnlock As TextBox = DarkText("", 340)
    Private lblReadState As New Label With {.AutoSize = True, .Font = Theme.UiFont(12, True), .ForeColor = Theme.DimC, .MaximumSize = New Size(700, 0),
                                            .Text = "ยังไม่ได้เชื่อมต่อ — กด 'ดูดไฟล์ ECU' ได้เลย โปรแกรมจะหาสายและต่อ ECU ให้เอง", .Margin = New Padding(3, 0, 3, 8)}
    Private readStarting As Boolean = False

    ' รหัสปลดล็อก ECU (hex 14 ไบต์) — ว่าง = ไม่ใช้; ผิดรูปแบบ = โยน Exception
    Private Function ParseUnlock() As Byte()
        Dim s = txtUnlock.Text.Trim().Replace("0x", "").Replace("0X", "")
        s = New String(s.Where(Function(c) Not (Char.IsWhiteSpace(c) OrElse c = "-"c OrElse c = ":"c OrElse c = ","c)).ToArray())
        If s = "" Then Return Nothing
        If s.Length <> 28 OrElse Not s.All(Function(c) Uri.IsHexDigit(c)) Then
            Throw New Exception("รหัสปลดล็อกต้องเป็นเลข hex 14 ไบต์ (28 ตัวอักษร) หรือเว้นว่างไว้")
        End If
        Dim b(13) As Byte
        For i = 0 To 13
            b(i) = Convert.ToByte(s.Substring(i * 2, 2), 16)
        Next
        Return b
    End Function

    ' 1 = อ่านแฟลชได้, 0 = ยังไม่ตอบคำสั่งอ่าน (ล็อก), -1 = ยังไม่ได้ตรวจ
    Private ecuReadable As Integer = -1

    Private fReadCard As NeonFrame
    Private txtReadStart As TextBox = DarkText("auto", 90)
    Private sizeChips As New List(Of NeonButton)
    Private Shared ReadOnly ChipSizes As String() = {"AUTO", "32 KB", "48 KB", "56 KB", "64 KB"}
    Private chkAdvRead As New CheckBox With {.Text = "ตัวเลือกขั้นสูง / รหัสปลดล็อก"}

    ' ไฮไลต์ปุ่มขนาดที่ตรงกับตัวเลือกปัจจุบัน
    Private Sub SyncSizeChips()
        Dim cur = Convert.ToString(cboSize.SelectedItem)
        For i = 0 To sizeChips.Count - 1
            Dim key = If(ChipSizes(i) = "AUTO", "อัตโนมัติ", ChipSizes(i))
            sizeChips(i).Selected = (cur = key)
            sizeChips(i).Invalidate()
        Next
    End Sub

    ' การ์ด "ดูดไฟล์" (วางในหน้า FLASH ที่ BuildKline)
    Private Sub BuildRead()
        fReadCard = New NeonFrame With {.Title = "⬇  ดูดไฟล์จาก ECU (READ)", .Dock = DockStyle.Fill, .Padding = New Padding(18, 46, 18, 10)}

        lblReadModel.Font = Theme.UiFont(13, True)
        lblReadBatt.Font = Theme.NumFont(12)
        lblReadBatt.Margin = New Padding(18, 3, 3, 3)
        Dim topRow As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False, .Margin = New Padding(0)}
        topRow.Controls.AddRange(New Control() {lblReadModel, lblReadBatt})
        lblReadState.MaximumSize = New Size(340, 0)

        ' ปุ่มเลือกขนาดแฟลช (ทางลัด) — ตัวเลือกจริงคือ cboSize เดียวกัน
        Dim lblSz As New Label With {.Text = "ขนาดแฟลช ECU (เลือกให้ตรงกับกล่อง หรือ AUTO ให้โปรแกรมตรวจเอง)", .AutoSize = True,
                                     .ForeColor = Theme.DimC, .MaximumSize = New Size(340, 0), .Margin = New Padding(2, 6, 2, 0)}
        Dim chipRow As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = True,
                                                 .MaximumSize = New Size(380, 0), .Margin = New Padding(0)}
        For Each t In ChipSizes
            Dim key = If(t = "AUTO", "อัตโนมัติ", t)
            Dim c As New NeonButton With {.Text = t, .Width = 74, .Height = 38, .Margin = New Padding(2)}
            AddHandler c.Click, Sub() cboSize.SelectedItem = key
            sizeChips.Add(c)
            chipRow.Controls.Add(c)
        Next
        AddHandler cboSize.SelectedIndexChanged, Sub() SyncSizeChips()

        btnReadGo.Width = 330
        Dim btns2 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False, .Margin = New Padding(0)}
        btnReadId.Width = 190
        btnCancel.Margin = New Padding(6, 3, 3, 3)
        btns2.Controls.AddRange(New Control() {btnReadId, btnCancel})

        ' ขั้นสูง (ซ่อนไว้ — ค่าเริ่มต้นใช้ได้เลย)
        Dim adv As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.TopDown, .WrapContents = False,
                                             .BackColor = Theme.PanelC, .Visible = False, .Margin = New Padding(0)}
        Dim r1 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        r1.Controls.Add(New Label With {.Text = "ขนาดอื่นๆ", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(0, 15, 4, 0)})
        r1.Controls.Add(cboSize)
        Dim r2 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        r2.Controls.Add(New Label With {.Text = "ชื่อไฟล์", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(0, 15, 4, 0)})
        txtReadName.Width = 240
        r2.Controls.Add(txtReadName)
        Dim r3 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        r3.Controls.Add(New Label With {.Text = "เริ่มอ่านที่ (hex)", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(0, 15, 4, 0)})
        r3.Controls.Add(txtReadStart)
        r3.Controls.Add(New Label With {.Text = "auto = หาเอง", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(4, 15, 0, 0)})
        Dim r4 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        r4.Controls.Add(New Label With {.Text = "รหัสปลดล็อก (hex 14 ไบต์)", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(0, 15, 4, 0)})
        txtUnlock.Width = 190
        r4.Controls.Add(txtUnlock)
        Dim pwHint As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .MaximumSize = New Size(340, 0),
                                      .Text = "ถ้าขึ้น 'ECU ไม่ตอบคำสั่งอ่านแฟลช' = กล่องล็อก ต้องใส่รหัสปลดล็อกของกล่องนั้น (ไม่อยู่ในโอเพนซอร์ส)"}
        adv.Controls.AddRange(New Control() {r1, r2, r3, r4, pwHint})
        chkAdvRead.ForeColor = Theme.DimC : chkAdvRead.AutoSize = True
        AddHandler chkAdvRead.CheckedChanged, Sub() adv.Visible = chkAdvRead.Checked

        ' sync ช่อง "เริ่มอ่านที่" กับช่อง "เริ่มเขียนที่" (txtStart ตัวเดียวกัน)
        txtReadStart.Text = txtStart.Text
        AddHandler txtReadStart.TextChanged, Sub() If txtStart.Text <> txtReadStart.Text Then txtStart.Text = txtReadStart.Text
        AddHandler txtStart.TextChanged, Sub() If txtReadStart.Text <> txtStart.Text Then txtReadStart.Text = txtStart.Text

        fReadCard.Controls.Add(VBox(readBar, topRow, lblReadState, lblSz, chipRow, btnReadGo, btns2, chkDouble, chkOpenTune, chkAdvRead, adv))

        AddHandler btnReadId.Click, Sub() RunOp("อ่านข้อมูล ECU", AddressOf DoReadId)
        AddHandler btnReadGo.Click, AddressOf OnReadClick
        opButtons.Add(btnReadId) : opButtons.Add(btnReadGo)
        SyncSizeChips()

        Dim t2 As New System.Windows.Forms.Timer With {.Interval = 500}
        AddHandler t2.Tick, Sub()
                                If Not fReadCard.Visible Then Return
                                Dim L = CurrentData()
                                Dim ok = (demoOn OrElse connected) AndAlso L IsNot Nothing AndAlso L.Batt > 0
                                lblReadBatt.Text = "แบตเตอรี่: " & If(ok, L.Batt.ToString("0.0") & " V", "--")
                                lblReadBatt.ForeColor = If(ok AndAlso L.Batt < 12.2, Theme.Bad, Theme.Good)
                                UpdateReadState()
                            End Sub
        t2.Start()
    End Sub

    ' ช่อง "เริ่มอ่านที่/เริ่มเขียนที่" มีค่าที่ผู้ใช้ใส่เองไหม (ไม่ใช่ว่าง/auto)
    Private Function StartIsUserSet() As Boolean
        Dim s = txtStart.Text.Trim().ToLower().Replace("0x", "")
        Return s <> "" AndAlso s <> "auto"
    End Function

    ' ตรวจไฟล์ที่เพิ่งดูดเสร็จ: ผลรวม checksum / พบ ECM ID ในไฟล์ / ตรงกับกล่องที่ต่ออยู่ / ข้อมูลว่างเปล่า
    ' (ช่วยเตือนทันทีถ้าเลือกขนาดหรือตำแหน่งเริ่มผิด — ไม่ขวางการบันทึกไฟล์)
    Private Sub CheckReadResult(data As Byte(), start As Integer)
        Dim blank As Integer = 0
        For Each b In data
            If b = &HFF OrElse b = 0 Then blank += 1
        Next
        If blank > data.Length * 0.98 Then
            Log("เตือน: ข้อมูลที่ดูดได้ว่างเปล่าเกือบทั้งหมด (FF/00) — ตำแหน่งเริ่มอ่านน่าจะผิด ลองใส่ 'เริ่มอ่านที่' เองใน ตัวเลือกขั้นสูง")
        End If
        Dim sum = HondaKLine.FileSum(data)
        Dim fk As String = ""
        Dim row = IdentifyFile(data, fk)
        If row IsNot Nothing Then
            Log($"ตรวจไฟล์: พบ ECM ID {fk} = {EcmField(row, 1)} ({EcmField(row, 0)})")
        Else
            Log("ตรวจไฟล์: ไม่พบ ECM ID ที่อยู่ในฐานข้อมูล (รุ่นใหม่ หรือขนาด/ตำแหน่งเริ่มอ่านอาจไม่ตรง)")
        End If
        If ecuModelKey.Length >= 10 AndAlso CheckMatch(data) = 0 Then
            Log("เตือน: ไม่พบ ECM ID ของกล่องที่ต่ออยู่ในไฟล์นี้ — ตรวจขนาดแฟลชและตำแหน่งเริ่มอ่านอีกครั้ง")
        End If
        If sum <> 0 Then
            Log($"เตือน: ผลรวม checksum = 0x{sum:X2} (ไฟล์ Honda ที่ถูกต้องมักได้ 0x00) — ถ้าดูดซ้ำแล้วได้ค่าเดิม อาจเป็นไฟล์ที่แก้มา/รุ่นที่ไม่ใช้กฎนี้")
        Else
            Log("ตรวจไฟล์: checksum ผ่าน (ผลรวม 0x00) ✔")
        End If
    End Sub

    ' อ่าน ECU ID + ค้นหารุ่นจากฐานข้อมูล
    Private Sub DoReadId(ct As CancellationToken)
        Dim id = ecu.ReadTable(&H0)
        If id Is Nothing Then
            Log("อ่าน ECU ID รอบแรกไม่ได้ [" & ecu.LastDebug & "] — ปลุก ECU แล้วลองอีกครั้ง")
            ecu.Init()
            id = ecu.ReadTable(&H0)
        End If
        If id Is Nothing Then
            BeginInvoke(New MethodInvoker(Sub() infoK.SetValue(0, "อ่านไม่ได้")))
            Throw New Exception("อ่าน ECU ID ไม่ได้ — บิดกุญแจ ON แล้วกดอ่านใหม่ [" & ecu.LastDebug & "]")
        End If
        Dim ecmId = HondaKLine.ToHex(id.Skip(2)).Replace(" ", "")
        Log("ECU ID: " & HondaKLine.ToHex(id))
        Dim key = If(ecmId.Length >= 10, ecmId.Substring(0, 10), ecmId)
        Dim part = "--", model = "ไม่พบรุ่นในฐานข้อมูล (เพิ่มใน ecudb.csv ได้)"
        Dim dbExtra = ""
        Dim erow As String() = Nothing
        If EcmDb.TryGetValue(key, erow) Then
            part = EcmField(erow, 0) : model = EcmField(erow, 1)
            Dim ckv = EcmHex(erow, 2), stv = EcmHex(erow, 3)
            If ckv > 0 Then dbExtra &= $"    Checksum @0x{ckv:X}"
            If ckv = 0 Then dbExtra &= "    Checksum: ไม่มีจุดแก้ (ตามตาราง)"
            If stv >= 0 Then dbExtra &= $"    เริ่มเขียน 0x{stv:X}"
            Log($"พบรุ่นในฐานข้อมูล: {model}  Part {part}" & dbExtra.Replace("    ", " · "))
        End If
        ' แสดง ECU ID / BIN ID / รหัสกล่อง ในช่องหน้า FLASH ทันที (ก่อนตรวจอย่างอื่นที่ใช้เวลา)
        Dim idHex = HondaKLine.ToHex(id.Skip(2))
        Dim binShown = String.Join(" ", Enumerable.Range(0, key.Length \ 2).Select(Function(i) key.Substring(i * 2, 2)))
        ecuModelKey = key
        detectedModel = If(part = "--", "", model)
        infoK.SetValue(0, idHex)
        infoK.SetValue(1, binShown)
        infoK.SetValue(2, If(part = "--", "ไม่พบในฐานข้อมูล", part))
        BeginInvoke(New MethodInvoker(Sub()
                                          lblReadModel.Text = model
                                          SetEcuInfo($"ECM ID: {key}    Part Code: {part}{dbExtra}    กำลังตรวจสถานะกล่อง...")
                                      End Sub))
        Dim fc = "--"
        Try
            Dim t = ecu.ReadTable(&H30)
            If t IsNot Nothing AndAlso t.Length > 3 Then fc = ((CInt(t(2)) << 8) Or t(3)).ToString()
        Catch
        End Try
        Dim readable As Boolean = False
        Try
            Dim pc As New List(Of Integer)
            Dim drw As String() = Nothing
            If EcmDb.TryGetValue(key, drw) Then
                Dim ds = EcmHex(drw, 3)
                If ds >= 0 Then pc.Add(ds)
            End If
            For Each a0 In New Integer() {0, &H8000, &H4000, &H2000}
                If Not pc.Contains(a0) Then pc.Add(a0)
            Next
            readable = (ecu.PrepareRead(pc.ToArray(), Nothing) >= 0)
        Catch
        End Try
        ecuReadable = If(readable, 1, 0)
        Log(If(readable, "ECU ตอบคำสั่งอ่านแฟลช — ดูดไฟล์ได้เลย", "ECU ยังไม่ตอบคำสั่งอ่านแฟลช (ล็อก/โหมดปกติ) — ถ้าจะดูดต้องใส่รหัสปลดล็อก"))
        BeginInvoke(New MethodInvoker(Sub()
                                          lblReadModel.Text = model
                                          RefreshLibrary()
                                          If lstWrite.SelectedItem Is Nothing AndAlso lstWrite.Items.Count > 0 Then lstWrite.SelectedIndex = 0
                                          If lstWrite.Items.Count = 0 Then
                                              infoK.SetValue(3, "ยังไม่มีไฟล์ (ดูดไฟล์ หรือ + เพิ่มไฟล์)") : infoK.SetValue(4, "—")
                                          Else
                                              RefreshFileCard()
                                          End If
                                          SetEcuInfo($"ECM ID: {key}    Part Code: {part}    จำนวนครั้งที่เขียน: {fc}{dbExtra}    อ่านแฟลช: {If(readable, "พร้อม", "ต้องปลดล็อก")}")
                                      End Sub))
        SetState(If(part = "--", "อ่านข้อมูลสำเร็จ (ไม่พบรุ่นในฐานข้อมูล)", "พบรุ่น: " & model), Theme.Good)
    End Sub

    ' ป้ายบอกสถานะหน้าดูดไฟล์ (ผู้ใช้เห็นว่ากดดูดได้เลยหรือไม่)
    Private Sub UpdateReadState()
        Dim t As String, c As Color
        If Not connected Then
            t = "ยังไม่ได้เชื่อมต่อ — กด 'ดูดไฟล์ ECU' ได้เลย โปรแกรมจะหาสายและต่อ ECU ให้เอง"
            c = Theme.DimC
        ElseIf busy Then
            t = "กำลังทำงานกับ ECU... (ปุ่มยกเลิกอยู่ด้านบน)"
            c = Theme.Accent2
        ElseIf ecuReadable = 1 Then
            t = "✔ ECU พร้อมให้ดูดไฟล์ — กดปุ่มด้านล่างได้เลย"
            c = Theme.Good
        ElseIf ecuReadable = 0 Then
            t = "⚠ กล่องนี้ยังไม่ตอบคำสั่งอ่านแฟลช (ล็อก) — ถ้ามีรหัสปลดล็อกของกล่อง ใส่ในช่องด้านล่างแล้วกดดูด"
            c = Theme.Warn
        Else
            t = "เชื่อมต่อแล้ว — กดดูดไฟล์ได้เลย (โปรแกรมจะตรวจกล่องให้ก่อน)"
            c = Theme.Good
        End If
        If lblReadState.Text <> t Then lblReadState.Text = t
        lblReadState.ForeColor = c
    End Sub

    Private Async Sub OnReadClick(sender As Object, e As EventArgs)
        If busy OrElse connecting OrElse readStarting Then Return
        If Not RequireLicense(False) Then Return
        readStarting = True
        Try
            ' ยังไม่ได้ต่อ -> หาสาย/ต่อ ECU ให้เอง (รอจนอ่านรหัสกล่องเสร็จ)
            If Not Await EnsureConnected() Then
                If connected Then SetState("ECU กำลังทำงานอื่นอยู่ — รอสักครู่แล้วกดดูดใหม่", Theme.Warn)
                Return
            End If
            ' ต่ออยู่แต่ยังไม่รู้รหัสกล่อง (เช่นรอบแรกอ่าน ID ไม่ได้) -> อ่านซ้ำก่อนดูด
            If ecuModelKey = "" Then
                RunOp("อ่านข้อมูล ECU", AddressOf DoReadId)
                Await WaitIdle(30)
                If Not connected Then Return
            End If
        Finally
            readStarting = False
        End Try
        StartRead()
    End Sub

    Private Sub StartRead()
        Dim name = txtReadName.Text.Trim()
        If name = "" Then
            Dim m = AutoModelName()
            name = $"{m}_ORI_{DateTime.Now:yyyyMMdd_HHmm}"
        End If
        For Each ch In Path.GetInvalidFileNameChars() : name = name.Replace(ch, "_"c) : Next
        Dim p = Path.Combine(libDir, name & ".bin")
        If File.Exists(p) AndAlso MessageBox.Show(Me, "มีไฟล์ชื่อนี้แล้ว เขียนทับไหม?", "ดูดไฟล์", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        Dim pw As Byte() = Nothing
        Try
            pw = ParseUnlock()
        Catch ex As Exception
            MessageBox.Show(Me, ex.Message, "รหัสปลดล็อก") : Return
        End Try
        ecu.FastReadChunk = If(chkFastRead.Checked, 128, 12)
        Dim dbl = chkDouble.Checked, openTune = chkOpenTune.Checked
        Dim info = ecuInfoText, model = lblReadModel.Text
        RunOp("กำลังดูดไฟล์", Sub(ct)
                                   Dim size = SelectedSize()
                                   Dim userStart = StartOffsetFor(size)            ' ค่าตามที่ตั้ง (auto = เดาจากขนาด)
                                   Dim userSet As Boolean = StartIsUserSet()
                                   ' ลำดับตำแหน่งเริ่มที่จะลองให้ ECU ตอบ: ผู้ใช้ระบุ = ค่านั้นค่าเดียว
                                   ' ไม่งั้น: ตารางรุ่น (รู้รุ่นจาก ECM ID) -> เดาตามขนาด 32/48/56/64 KB -> 0 -> 0x8000 -> 0x4000 -> 0x2000
                                   Dim dbStart = -1
                                   Dim drow As String() = Nothing
                                   If ecuModelKey <> "" AndAlso EcmDb.TryGetValue(ecuModelKey, drow) Then dbStart = EcmHex(drow, 3)
                                   Dim cl As New List(Of Integer)
                                   If userSet Then
                                       cl.Add(userStart)
                                   Else
                                       If dbStart >= 0 Then cl.Add(dbStart)
                                       If size > 0 AndAlso Not cl.Contains(userStart) Then cl.Add(userStart)
                                       For Each a0 In New Integer() {0, &H8000, &H4000, &H2000}
                                           If Not cl.Contains(a0) Then cl.Add(a0)
                                       Next
                                   End If
                                   Dim cands As Integer() = cl.ToArray()
                                   Dim start = ecu.PrepareRead(cands, pw)
                                   If start < 0 Then
                                       ecuReadable = 0
                                       Throw New Exception("ECU ไม่ตอบคำสั่งอ่านแฟลช (82 82 00) — กล่องยังล็อก/อยู่โหมดปกติ ต้องใส่รหัสปลดล็อกของกล่องในช่อง 'ตัวเลือกขั้นสูง' แล้วกดดูดใหม่  [" & ecu.LastDebug & "]")
                                   End If
                                   ecuReadable = 1
                                   Log(If(size = 0, $"ดูดไฟล์ (ตรวจขนาดอัตโนมัติ) เริ่มที่ 0x{start:X}...", $"ดูดไฟล์ {size \ 1024} KB เริ่มที่ 0x{start:X}..."))
                                   Dim data = ecu.ReadFlash(start, size, AddressOf SetProgress, ct)
                                   If dbl Then
                                       SetState("ดูดรอบที่ 2 เพื่อเทียบ...", Theme.Accent2)
                                       Dim data2 = ecu.ReadFlash(start, data.Length, AddressOf SetProgress, ct)
                                       If Not data2.SequenceEqual(data) Then
                                           Log("เตือน: ดูด 2 รอบแล้วข้อมูลไม่ตรงกัน! เช็คสาย/แบต แล้วลองใหม่")
                                           SetState("ดูด 2 รอบไม่ตรงกัน — ไม่บันทึกไฟล์", Theme.Bad)
                                           Return
                                       End If
                                       Log("ดูด 2 รอบ ตรงกันทุกไบต์ ✔")
                                   End If
                                   CheckReadResult(data, start)
                                   File.WriteAllBytes(p, data)
                                   Try
                                       File.WriteAllText(Path.ChangeExtension(p, ".txt"),
                                           $"File: {Path.GetFileName(p)}{vbCrLf}Date: {DateTime.Now:yyyy-MM-dd HH:mm:ss}{vbCrLf}" &
                                           $"Model: {model}{vbCrLf}{info}{vbCrLf}Size: {data.Length} bytes{vbCrLf}Start: 0x{start:X}{vbCrLf}Sum8: 0x{HondaKLine.FileSum(data):X2}{vbCrLf}")
                                   Catch
                                   End Try
                                   Log($"บันทึก {p} ({data.Length:N0} ไบต์, ผลรวม 0x{HondaKLine.FileSum(data):X2})")
                                   SetState("ดูดไฟล์สำเร็จ ✔", Theme.Good)
                                   BeginInvoke(New MethodInvoker(Sub()
                                                                     RefreshLibrary(Path.GetFileName(p))
                                                                     If openTune Then OpenBin(p)
                                                                 End Sub))
                               End Sub)
    End Sub
End Class
