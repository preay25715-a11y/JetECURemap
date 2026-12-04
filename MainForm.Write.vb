' ============================================================================
'  MainForm.Write.vb  -  หน้า "อัดไฟล์" (เขียนไฟล์ .bin ลง ECU)
'  เลือกไฟล์ -> ติ๊กเช็คลิสต์ความปลอดภัย 3 ข้อ -> กดอัดไฟล์
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.IO
Imports System.Linq
Imports System.Threading
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private fWriteCard As NeonFrame
    Private lblFileName As New Label With {.AutoSize = True, .Font = Theme.UiFont(13, True), .ForeColor = Theme.TextC, .Text = "ยังไม่ได้เลือกไฟล์"}
    Private lblFileInfo As New Label With {.AutoSize = True, .Font = Theme.UiFont(10), .ForeColor = Theme.DimC, .Text = "เลือกไฟล์จากคลังด้านซ้าย"}

    Private chkSafe1 As New CheckBox With {.Text = "ดูดไฟล์เดิมเก็บไว้แล้ว (หรือเปิดสำรองอัตโนมัติ)"}
    Private chkSafe2 As New CheckBox With {.Text = "แบตเต็ม/ต่อสายชาร์จ — ไม่ปิดกุญแจ ไม่ดึงสายขณะเขียน"}
    Private chkSafe3 As New CheckBox With {.Text = "ไฟล์ตรงกับรุ่น ECU คันนี้แล้ว"}
    Private chkModelLock As New CheckBox With {.Text = "ล็อกรุ่น — ไม่เขียนถ้าไฟล์ไม่ตรงกล่อง (กันกล่องหลับ)", .Checked = True}
    Private chkDry As New CheckBox With {.Text = "โหมดทดสอบ (ไม่เขียนจริง) — ตรวจไฟล์เท่านั้น", .Checked = False}
    Private lblMatch As New Label With {.AutoSize = True, .Font = Theme.UiFont(11, True), .ForeColor = Theme.DimC, .Text = "ตรวจไฟล์กับกล่อง: —"}
    Private lblBinId As New Label With {.AutoSize = True, .Font = Theme.UiFont(10.5F), .ForeColor = Theme.Accent2, .Text = "BIN ID: —"}
    Private stepLbls As New List(Of Label)
    Private btnResetFile As New NeonButton With {.Text = "รีเซ็ตไฟล์", .Width = 150, .Height = 52}
    Private chkAutoCk As New CheckBox With {.Text = "แก้ Checksum อัตโนมัติก่อนเขียน", .Checked = True}
    Private chkVerify As New CheckBox With {.Text = "อ่านกลับมาตรวจหลังเขียน (Verify)", .Checked = True}
    Private chkBackup As New CheckBox With {.Text = "ดูดไฟล์สำรองก่อนเขียนทุกครั้ง (แนะนำ)", .Checked = True}
    Private chkAdv As New CheckBox With {.Text = "ตัวเลือกขั้นสูง (ปกติไม่ต้องแก้)"}
    Private lblAutoOffsets As New Label With {.AutoSize = True, .ForeColor = Theme.Accent2, .Font = Theme.UiFont(11, True), .Text = "เริ่มเขียน / Checksum: โปรแกรมหาให้เองเมื่อเลือกไฟล์"}
    Private txtStart As TextBox = DarkText("auto", 90)
    Private txtCkFlash As TextBox = DarkText("", 100)
    Private btnWriteGo As New NeonButton With {.Text = "⚡ อัดไฟล์ลง ECU", .Width = 240, .Height = 52, .Glow = Theme.Bad, .Enabled = False}
    Private btnFix As New NeonButton With {.Text = "แก้ Checksum ไฟล์นี้", .Width = 200, .Height = 52}

    ' การ์ด "อัดไฟล์" (วางในหน้า FLASH ที่ BuildKline) — คลังไฟล์ใช้ร่วมกับการ์ดดูดไฟล์
    Private Sub BuildWrite()
        fWriteCard = New NeonFrame With {.Title = "⚡  อัดไฟล์ลง ECU (WRITE)", .Dock = DockStyle.Fill, .Padding = New Padding(18, 46, 18, 10)}

        Dim steps As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False, .Margin = New Padding(0)}
        For Each t In New String() {"① ต่อ ECU", "② อ่านกล่อง", "③ เลือกไฟล์", "④ เช็คลิสต์"}
            Dim l As New Label With {.Text = t, .AutoSize = False, .Width = 78, .Height = 30, .TextAlign = ContentAlignment.MiddleCenter,
                                     .Font = Theme.UiFont(9, True), .ForeColor = Theme.DimC, .BackColor = Theme.PanelC, .Margin = New Padding(2)}
            stepLbls.Add(l) : steps.Controls.Add(l)
        Next
        For Each l In New Label() {lblFileName, lblFileInfo, lblBinId, lblMatch, lblAutoOffsets}
            l.MaximumSize = New Size(340, 0)
        Next

        Dim advRow As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        advRow.Controls.Add(New Label With {.Text = "เริ่มเขียนที่ (hex)", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(0, 15, 4, 0)})
        advRow.Controls.Add(txtStart)
        Dim advRow2 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        advRow2.Controls.Add(New Label With {.Text = "ตำแหน่ง Checksum (hex)", .AutoSize = True, .ForeColor = Theme.DimC, .Margin = New Padding(0, 15, 4, 0)})
        advRow2.Controls.Add(txtCkFlash)

        ' ปุ่มอัด + วงกลม ENTER
        ringWrite.Size = New Size(76, 76)
        ringWrite.Margin = New Padding(6, 0, 0, 0)
        btnWriteGo.Height = 60
        Dim goRow As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False, .Margin = New Padding(0)}
        goRow.Controls.AddRange(New Control() {btnWriteGo, ringWrite})
        Dim cancelW As New NeonButton With {.Text = "ยกเลิก (ก่อนเริ่มเขียน)", .Width = 220, .Height = 44, .Glow = Theme.Warn}
        AddHandler cancelW.Click, Sub() If opCts IsNot Nothing Then opCts.Cancel()

        ' ตัวเลือกขั้นสูง — ซ่อนไว้ (ค่าเริ่มต้นปลอดภัยอยู่แล้ว)
        Dim adv As New FlowLayoutPanel With {.AutoSize = True, .FlowDirection = FlowDirection.TopDown, .WrapContents = False, .BackColor = Theme.PanelC, .Visible = False, .Margin = New Padding(0)}
        For Each c In New CheckBox() {chkBackup, chkModelLock, chkAutoCk, chkVerify, chkDry}
            c.ForeColor = Theme.TextC : c.AutoSize = True
            adv.Controls.Add(c)
        Next
        adv.Controls.Add(advRow)
        adv.Controls.Add(advRow2)
        Dim advBtns As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        btnFix.Width = 150 : btnResetFile.Width = 130
        advBtns.Controls.AddRange(New Control() {btnFix, btnResetFile})
        adv.Controls.Add(advBtns)
        chkAdv.ForeColor = Theme.DimC : chkAdv.AutoSize = True
        AddHandler chkAdv.CheckedChanged, Sub() adv.Visible = chkAdv.Checked

        fWriteCard.Controls.Add(VBox(steps, lblFileName, lblFileInfo, lblBinId, lblMatch,
                                     chkSafe1, chkSafe2, chkSafe3, lblAutoOffsets, goRow, cancelW, chkAdv, adv))

        txtCkFlash.Text = txtCkOffset.Text
        AddHandler txtCkFlash.TextChanged, Sub() txtCkOffset.Text = txtCkFlash.Text
        For Each c In New CheckBox() {chkSafe1, chkSafe2, chkSafe3}
            AddHandler c.CheckedChanged, Sub() UpdateWriteEnabled()
        Next
        AddHandler btnWriteGo.Click, AddressOf OnWriteClick
        AddHandler btnFix.Click, AddressOf OnFixClick
        AddHandler btnResetFile.Click, AddressOf OnResetFile
        opButtons.Add(btnFix)
        Dim st As New System.Windows.Forms.Timer With {.Interval = 500}
        AddHandler st.Tick, Sub() UpdateSteps()
        st.Start()
    End Sub

    Private Sub UpdateSteps()
        If stepLbls.Count < 4 Then Return
        Dim done = New Boolean() {connected, ecuModelKey <> "", SelectedLibFile() IsNot Nothing,
                                  chkSafe1.Checked AndAlso chkSafe2.Checked AndAlso chkSafe3.Checked}
        For i = 0 To 3
            stepLbls(i).ForeColor = If(done(i), Theme.Good, Theme.DimC)
            stepLbls(i).BackColor = If(done(i), Color.FromArgb(24, 40, 36), Theme.PanelC)
        Next
    End Sub

    ' หา ECM ID ของกล่อง (5 ไบต์แรกของ ECU ID) ภายในไฟล์ : 1 = เจอ, 0 = ไม่เจอ, -1 = ยังไม่ทราบ ID กล่อง
    Private Function CheckMatch(data As Byte()) As Integer
        If ecuModelKey.Length < 10 Then Return -1
        Dim key(4) As Byte
        Try
            For i = 0 To 4 : key(i) = Convert.ToByte(ecuModelKey.Substring(i * 2, 2), 16) : Next
        Catch
            Return -1
        End Try
        If FindBytes(data, key) >= 0 Then Return 1
        ' บางรุ่นเก็บ ECM ID แบบกลับบิต (ตามที่ HondaECU กลับบิต 5 ไบต์ที่ ecmidaddr) — รับทั้งสองแบบ
        Dim inv(4) As Byte
        For i = 0 To 4 : inv(i) = CByte(key(i) Xor &HFF) : Next
        Return If(FindBytes(data, inv) >= 0, 1, 0)
    End Function

    Private Shared Function FindBytes(data As Byte(), key As Byte()) As Integer
        For i = 0 To data.Length - key.Length
            Dim ok = True
            For j = 0 To key.Length - 1
                If data(i + j) <> key(j) Then ok = False : Exit For
            Next
            If ok Then Return i
        Next
        Return -1
    End Function

    ' รู้จักรุ่นจากไฟล์ (หา ECM ID ที่อยู่ในฐานข้อมูลภายในไฟล์) -> "ECM ID · Part · รุ่น"
    Private Function DetectBinModel(data As Byte()) As String
        Dim k As String = ""
        Dim v = IdentifyFile(data, k)
        If v Is Nothing Then Return ""
        Return $"{k}  ·  {EcmField(v, 0)}  ·  {EcmField(v, 1)}"
    End Function

    Private Sub OnResetFile(sender As Object, e As EventArgs)
        Dim p = SelectedLibFile()
        If p Is Nothing Then MessageBox.Show(Me, "เลือกไฟล์ในคลังก่อน") : Return
        Dim o = p & ".orig"
        If Not File.Exists(o) Then MessageBox.Show(Me, "ไฟล์นี้ยังไม่เคยถูกแก้ด้วยโปรแกรม (ไม่มีต้นฉบับให้กู้)") : Return
        File.Copy(o, p, True)
        Log("รีเซ็ตไฟล์กลับเป็นต้นฉบับ: " & Path.GetFileName(p))
        RefreshLibrary(Path.GetFileName(p)) : RefreshFileCard()
    End Sub

    Private Sub UpdateWriteEnabled()
        btnWriteGo.Enabled = Not busy AndAlso chkSafe1.Checked AndAlso chkSafe2.Checked AndAlso chkSafe3.Checked
        btnWriteGo.Invalidate()
        ringWrite.Enabled = btnWriteGo.Enabled
    End Sub

    Private Sub RefreshFileCard()
        Dim p = SelectedLibFile()
        If p Is Nothing OrElse Not File.Exists(p) Then Return
        Dim b = File.ReadAllBytes(p)
        Dim s = HondaKLine.FileSum(b)
        lblFileName.Text = Path.GetFileName(p) & $"   ({b.Length / 1024.0:0.0} KB)"
        Dim ck = GetChecksumOffset(b.Length)
        Dim so = StartOffsetFor(b, p)
        Dim soTxt = If(offGuessed, " (เดา — ตรวจก่อนเขียน)", "")
        lblFileInfo.Text = $"เริ่มเขียนที่ 0x{so:X4}{soTxt} · " &
                           If(s = 0, "checksum ผ่าน ✔", $"checksum ยังไม่ผ่าน (ผลรวม 0x{s:X2})" & If(ck >= 0 AndAlso chkAutoCk.Checked, " — จะแก้อัตโนมัติก่อนเขียน", " — กด 'แก้ Checksum'"))
        lblFileInfo.ForeColor = If(s = 0, Theme.Good, Theme.Warn)
        infoK.SetValue(3, Path.GetFileName(p))
        infoK.SetValue(4, $"0x{so:X4}" & If(offGuessed, " (เดา)", ""))
        Dim ckAuto = If(s = 0, -1, AutoChecksumOffset(b))
        lblAutoOffsets.Text = $"เริ่มเขียนที่ 0x{so:X4} ({offSrc})  ·  Checksum " & If(s = 0, "ผ่านแล้ว", If(ckAuto >= 0, $"จะแก้ที่ 0x{ckAuto:X}" & If(ckGuessed, " (เดา)", ""), If(ckNone, "ตารางรุ่นไม่มีจุดแก้ (ผลรวมต้องผ่านเอง)", "หาตำแหน่งไม่ได้")))
        Dim cls = $"ไฟล์ {b.Length \ 1024} KB"
        Dim bid = DetectBinModel(b)
        lblBinId.Text = $"BIN ID: {If(bid = "", "ไม่พบในฐานข้อมูล (เพิ่มได้ที่ เครื่องมือ → เมนูไฟล์)", bid)}   ·   {cls}"
        Dim m = CheckMatch(b)
        lblMatch.Text = "ตรวจไฟล์กับกล่อง: " & If(m = 1, "✔ ตรงกัน · พร้อมอัด", If(m = 0, "✘ ไม่ตรงกับกล่องที่ต่ออยู่!", "— (อ่านข้อมูลกล่องก่อนเพื่อเทียบ)"))
        lblMatch.ForeColor = If(m = 1, Theme.Good, If(m = 0, Theme.Bad, Theme.DimC))
    End Sub

    Private Sub OnWriteClick(sender As Object, e As EventArgs)
        If Not RequireLicense(False) Then Return
        If Not connected Then
            MessageBox.Show(Me, "ยังไม่ได้เชื่อมต่อ ECU — กด 'เชื่อมต่อ' ที่แถบด้านบนก่อน (ถ้าเชื่อมต่อไม่ได้ ดูข้อความใน Log ด้านล่าง)", "ECU")
            Return
        End If
        Dim pw As Byte() = Nothing
        Try
            pw = ParseUnlock()
        Catch ex As Exception
            MessageBox.Show(Me, ex.Message, "รหัสปลดล็อก") : Return
        End Try
        Dim p = SelectedLibFile()
        If p Is Nothing Then MessageBox.Show(Me, "เลือกไฟล์ในคลังก่อน") : Return
        Dim data = File.ReadAllBytes(p)
        If data.Length Mod 128 <> 0 Then MessageBox.Show(Me, "ขนาดไฟล์ไม่ถูกต้อง (ต้องหาร 128 ลงตัว)") : Return
        Dim want = SelectedSize()
        If want > 0 AndAlso want <> data.Length Then
            If MessageBox.Show(Me, $"ขนาดไฟล์ {data.Length \ 1024} KB ไม่ตรงกับขนาดแฟลชที่เลือกไว้ ({want \ 1024} KB)" & vbCrLf & "ไปต่อด้วยขนาดของไฟล์นี้ไหม?", "ขนาดไฟล์", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
        End If
        If HondaKLine.FileSum(data) <> 0 Then
            Dim ck = AutoChecksumOffset(data)
            If chkAutoCk.Checked AndAlso ck >= 0 Then
                If ckGuessed AndAlso MessageBox.Show(Me, $"ไม่ทราบตำแหน่ง Checksum ของรุ่นนี้" & vbCrLf & $"โปรแกรมเดาจากไบต์ว่างท้ายไฟล์ได้ 0x{ck:X}" & vbCrLf & "ใช้ตำแหน่งนี้แก้ Checksum ไหม? (ถ้าไม่แน่ใจ ตอบ No แล้วใส่ตำแหน่งในตัวเลือกขั้นสูง)", "Checksum", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
                HondaKLine.FixChecksum(data, ck)
                Log($"แก้ checksum อัตโนมัติที่ 0x{ck:X}" & If(ckGuessed, " (เดา)", ""))
            ElseIf ckNone Then
                MessageBox.Show(Me, "Checksum ของไฟล์นี้ยังไม่ผ่าน (ผลรวมไม่เป็น 0)" & vbCrLf &
                                "รุ่นนี้ตารางของ HondaECU ระบุตำแหน่ง Checksum = 0 ซึ่งโปรแกรมไม่แก้ให้ (HondaECU เองก็ไม่แก้ไบต์ตำแหน่ง 0)" & vbCrLf &
                                "ใช้ไฟล์ที่ผลรวมผ่านอยู่แล้ว หรือถ้ารู้ตำแหน่ง Checksum จริง ให้ใส่ใน 'ตัวเลือกขั้นสูง'", "Checksum", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            Else
                MessageBox.Show(Me, "Checksum ยังไม่ผ่าน และหาตำแหน่งแก้ไม่ได้ — เปิด 'ตัวเลือกขั้นสูง' แล้วใส่ตำแหน่ง Checksum") : Return
            End If
        End If
        Dim start = StartOffsetFor(data, p)
        If offGuessed Then
            If MessageBox.Show(Me, $"ไม่พบตำแหน่งเริ่มเขียนของไฟล์ {data.Length \ 1024} KB นี้ในตารางรุ่น" & vbCrLf &
                                   $"โปรแกรมเดาเป็น 0x{start:X} ({offSrc})" & vbCrLf & vbCrLf &
                                   "ถ้าไม่ตรงกับตำแหน่งจริงของกล่อง การเขียนอาจทำให้ ECU เสีย" & vbCrLf &
                                   "แนะนำ: ดูดไฟล์จากกล่องคันนี้ด้วยโปรแกรมก่อน แล้วใช้ไฟล์นั้น (โปรแกรมจดตำแหน่งที่ใช้ตอนดูดไว้ให้)" & vbCrLf & vbCrLf &
                                   $"ใช้ 0x{start:X} ต่อไหม?", "ตำแหน่งเริ่มเขียน", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
        End If
        If chkModelLock.Checked Then
            Dim m = CheckMatch(data)
            If m = 0 Then
                MessageBox.Show(Me, "ไฟล์นี้ไม่ตรงกับกล่องที่ต่ออยู่ — หยุดเพื่อกันกล่องหลับ" & vbCrLf & "(ปิด 'ล็อกรุ่น' ได้ถ้าแน่ใจ)", "ล็อกรุ่น", MessageBoxButtons.OK, MessageBoxIcon.Stop)
                Return
            ElseIf m = -1 Then
                If MessageBox.Show(Me, "ยังไม่ได้อ่านข้อมูลกล่อง จึงตรวจรุ่นไม่ได้ ต้องการไปต่อไหม?", "ล็อกรุ่น", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
            End If
        End If
        If chkDry.Checked Then
            Log($"โหมดทดสอบ: {Path.GetFileName(p)} {data.Length \ 1024} KB เริ่ม 0x{start:X4} checksum ผ่าน — ไม่ได้เขียนจริง")
            SetState("โหมดทดสอบ: ผ่านการตรวจทั้งหมด (ไม่ได้เขียนจริง)", Theme.Good)
            MessageBox.Show(Me, "โหมดทดสอบ: ไฟล์พร้อมอัด (ยังไม่ได้เขียนลง ECU)" & vbCrLf & "ปิดโหมดทดสอบเพื่ออัดจริง", "ทดสอบ")
            Return
        End If
        Dim warn = "การเขียนไฟล์เป็นฟังก์ชันทดลอง" & vbCrLf &
                   "• ห้ามดึงสายหรือปิดกุญแจระหว่างเขียน" & vbCrLf &
                   "• ไฟล์ผิดรุ่นอาจทำให้ ECU เสีย" & vbCrLf & vbCrLf &
                   $"เขียน {Path.GetFileName(p)} ({data.Length \ 1024} KB) เริ่มที่ 0x{start:X4} (ที่มา: {offSrc}) ?"
        If MessageBox.Show(Me, warn, "ยืนยันการเขียน", MessageBoxButtons.YesNo, MessageBoxIcon.Warning,
                           MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
        Dim doBackup = chkBackup.Checked, doVerify = chkVerify.Checked
        Dim model = AutoModelName()
        Dim fname = Path.GetFileName(p)

        RunOp("กำลังเขียน Fast Keihin", Sub(ct)
                                             Dim result = "ไม่สำเร็จ"
                                             Try
                                                 ' 1) ตรวจสถานะ ECU (ลำดับเดียวกับ HondaECU)
                                                 Dim st = ecu.DetectState()
                                                 Log("สถานะ ECU: " & HondaKLine.StateText(st))
                                                 Select Case st
                                                     Case EcuState.Off
                                                         Throw New Exception("ECU ไม่ตอบสนอง — เช็คสาย / บิดกุญแจ ON แล้วลองใหม่  [" & ecu.LastDebug & "]")
                                                     Case EcuState.ReadMode
                                                         Throw New Exception("ECU อยู่โหมดอ่าน เขียนไม่ได้ — ปิดกุญแจ 10 วินาที แล้วเปิดใหม่")
                                                     Case EcuState.WriteError
                                                         Throw New Exception("bootloader ของ ECU แจ้งผิดพลาด — ปิดกุญแจ 10 วินาที แล้วเปิดใหม่")
                                                     Case EcuState.Unknown
                                                         Throw New Exception("ไม่ทราบสถานะ ECU (ตอบแต่ ID ว่าง) — ปิด/เปิดกุญแจแล้วลองใหม่")
                                                 End Select

                                                 ' 2) ไฟล์สำรอง — ทำได้เฉพาะกล่องที่ตอบคำสั่งอ่านแฟลช (ถ้าไม่ได้ ถามก่อนว่าจะไปต่อไหม)
                                                 Dim canRead As Boolean = False
                                                 If doBackup AndAlso st = EcuState.OK Then canRead = (ecu.PrepareRead(New Integer() {start}, pw) >= 0)
                                                 If doBackup Then
                                                     If canRead Then
                                                         SetState("กำลังดูดไฟล์สำรอง", Theme.Accent2)
                                                         Dim bak = ecu.ReadFlash(start, data.Length, AddressOf SetProgress, ct)
                                                         Dim bp = Path.Combine(libDir, $"{model}_BACKUP_{DateTime.Now:yyyyMMdd_HHmmss}.bin")
                                                         File.WriteAllBytes(bp, bak)
                                                         Log("สำรองไฟล์เดิม: " & bp)
                                                     Else
                                                         Log("ดูดไฟล์สำรองไม่ได้ — ECU ไม่ตอบคำสั่งอ่านแฟลช (ยังล็อกหรืออยู่โหมดกู้)")
                                                         Dim goOn As Boolean = False
                                                         Invoke(New MethodInvoker(Sub()
                                                                                      goOn = MessageBox.Show(Me, "ดูดไฟล์เดิมจาก ECU เก็บไว้ไม่ได้ (กล่องยังล็อก)" & vbCrLf & vbCrLf &
                                                                                                           "ถ้าอัดต่อ จะไม่มีไฟล์เดิมให้กู้คืน หากไฟล์ใหม่ผิดรุ่น/เสียหาย กล่องอาจใช้งานไม่ได้" & vbCrLf &
                                                                                                           "ต้องการอัดต่อโดยไม่มีไฟล์สำรองไหม?", "ไม่มีไฟล์สำรอง",
                                                                                                           MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) = DialogResult.Yes
                                                                                  End Sub))
                                                         If Not goOn Then Throw New OperationCanceledException()
                                                     End If
                                                 End If
                                                 ct.ThrowIfCancellationRequested()

                                                 ' 3) เข้าโหมดเขียน
                                                 SetState("กำลังเข้าโหมดเขียน...", Theme.Warn)
                                                 Select Case st
                                                     Case EcuState.OK, EcuState.RecoverMode
                                                         ecu.EnterWriteMode()
                                                     Case EcuState.RecoverNew
                                                         ecu.EnterRecoverMode()
                                                     Case EcuState.WriteMode
                                                         Log("ECU อยู่โหมดเขียนอยู่แล้ว")
                                                 End Select
                                                 ecu.ErasedStarted = False
                                                 SetState("กำลังลบแฟลช", Theme.Warn)
                                                 If Not ecu.PreWrite(ct) Then
                                                     If ecu.ErasedStarted Then
                                                         SetState("⚠ ลบแฟลชค้าง — ห้ามปิดกุญแจ/ถอดสาย กดอัดไฟล์ใหม่ทันที", Theme.Bad)
                                                         Throw New Exception("ลบแฟลชเริ่มแล้วแต่ไม่จบ — ห้ามปิดกุญแจ/ถอดสาย ให้กดอัดไฟล์ใหม่ทันที (กล่องไม่มีโปรแกรมจนกว่าจะเขียนสำเร็จ)  [" & ecu.LastDebug & "]")
                                                     End If
                                                     Throw New Exception("ECU ไม่เข้าโหมดเขียน — ปิดกุญแจ 10 วินาที เปิดใหม่ แล้วกดอัดอีกครั้ง (ถ้าเพิ่งปลดล็อกดูดไฟล์ไป ให้ปิด/เปิดกุญแจก่อน)  [" & ecu.LastDebug & "]")
                                                 End If
                                                 SetState("กำลังเขียน Fast Keihin... ห้ามปิดกุญแจ", Theme.Bad)
                                                 If Not ecu.WriteFlashBlocks(data, start, AddressOf SetProgress, CancellationToken.None) Then
                                                     SetState("เขียนไม่สำเร็จ — กดเขียนใหม่ (ห้ามปิดกุญแจ)", Theme.Bad)
                                                     Throw New Exception("เขียนไม่สำเร็จ — ห้ามปิดกุญแจ กดอัดไฟล์ใหม่ทันที")
                                                 End If
                                                 Dim okPost = ecu.PostWrite()
                                                 If doVerify Then
                                                     Thread.Sleep(1500)
                                                     Dim vOk As Boolean = False
                                                     Try
                                                         If ecu.Init() Then
                                                             Dim vs = ecu.PrepareRead(New Integer() {start}, pw)
                                                             If vs >= 0 Then
                                                                 SetState("กำลังตรวจสอบ (Verify)", Theme.Accent2)
                                                                 Dim back = ecu.ReadFlash(vs, data.Length, AddressOf SetProgress, CancellationToken.None)
                                                                 vOk = True
                                                                 If back.SequenceEqual(data) Then
                                                                     Log("Verify ผ่าน ✔ ข้อมูลตรงกันทุกไบต์")
                                                                 Else
                                                                     Log("Verify ไม่ตรง! ลองเขียนใหม่")
                                                                     okPost = False
                                                                 End If
                                                             End If
                                                         End If
                                                     Catch ex As Exception
                                                         Log("Verify ไม่ได้ (ECU อาจต้องปิด/เปิดกุญแจก่อน): " & ex.Message)
                                                     End Try
                                                     If Not vOk Then Log("ข้าม Verify — ECU ดูดกลับมาเทียบไม่ได้ในตอนนี้ (ดูผลจาก PostWrite แทน)")
                                                 End If
                                                 If okPost Then
                                                     result = "สำเร็จ"
                                                     SetState("เขียนสำเร็จ ✔  ปิดกุญแจ 10 วิ แล้วเปิดใหม่", Theme.Good)
                                                 Else
                                                     result = "ไม่ยืนยัน"
                                                     SetState("เขียนครบ แต่ยังไม่ยืนยัน — ปิด/เปิดกุญแจแล้วเช็ค", Theme.Warn)
                                                 End If
                                             Finally
                                                 Try
                                                     File.AppendAllText(Path.Combine(Application.StartupPath, "write_history.txt"),
                                                                        $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  {fname}  {data.Length \ 1024}KB  {result}{vbCrLf}")
                                                 Catch
                                                 End Try
                                             End Try
                                         End Sub)
    End Sub
End Class
