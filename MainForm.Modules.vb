' ============================================================================
'  MainForm.Modules.vb  -  หมวด 03 ROM & LOCK, 04 SMART DIAG, 05 RESET LAB, 06 KEY & DATA + แถบข้อมูลกล่อง
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.Threading
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private infoK As New InfoStrip("ECU ID", "BIN ID", "รหัสกล่อง", "ไฟล์", "ตำแหน่งเริ่มเขียน")
    Private ringWrite As New RingButton With {.Text = "อัด", .SubText = "ENTER", .RingColor = Theme.Bad}
    Private btnRstDtc As New NeonButton With {.Text = "ลบ DTC (K-line)", .Width = 240, .Height = 52, .Glow = Theme.Bad}
    Private btnRstInit As New NeonButton With {.Text = "เชื่อมต่อ/ปลุก ECU ใหม่", .Width = 240, .Height = 52}
    Private btnKeyId As New NeonButton With {.Text = "อ่านข้อมูล ECU (ตาราง 00)", .Width = 280, .Height = 52}

    Private lic As LicenseInfo = LicenseManager.Load()
    Private lblLicStatus As New Label With {.AutoSize = True, .MaximumSize = New Size(380, 0), .ForeColor = Theme.Accent2,
                                            .Font = Theme.UiFont(11, True), .Margin = New Padding(4, 12, 4, 0)}

    ' ตรวจสิทธิ์ก่อนใช้ฟังก์ชันที่ล็อก (needFull = ต้องแพ็กเกจ FULL สำหรับ CAN)
    Private Function RequireLicense(needFull As Boolean) As Boolean
        lic = LicenseManager.Load()
        If lic.Valid AndAlso (Not needFull OrElse lic.Plan = LicPlan.Full) Then Return True
        Dim why = If(lic.Valid, "ฟังก์ชันนี้ต้องใช้แพ็กเกจ FULL (K-line + CAN)", "ฟังก์ชันนี้ต้องเปิดใช้งาน License ก่อน")
        If MessageBox.Show(Me, why & vbCrLf & "เปิดหน้า License ตอนนี้ไหม?", "License", MessageBoxButtons.YesNo) = DialogResult.Yes Then ShowLicense()
        Return False
    End Function

    Private Sub ShowLicense()
        Using d As New LicenseDialog(LicenseManager.Load())
            d.ShowDialog(Me)
            lic = LicenseManager.Load()
            lblLicStatus.Text = lic.StatusText
        End Using
    End Sub

    Private Sub BuildModules()
        ' ---- 03 ROM & LOCK : เปรียบเทียบไฟล์ / เมนูไฟล์
        MakeTabHost(pageRom, New String() {"เปรียบเทียบไฟล์", "เมนูไฟล์ / ฐานรุ่น", "ตารางรุ่น HondaECU"},
                    New Control() {toolPanels(1), toolPanels(3), toolPanels(4)})

        ' ---- 04 SMART DIAG : Dashboard / DTC / Log
        MakeTabHost(pageDiag, New String() {"ข้อมูลสด", "DTC / ข้อมูล ECU", "บันทึก Log CSV"},
                    New Control() {pageLive, toolPanels(0), toolPanels(2)},
                    Sub(i) bottomFrame.Visible = (i <> 0))

        BuildLive()
        ' ---- 05 RESET LAB
        Dim rst As New NeonFrame With {.Title = "RESET LAB — คืนค่า / ล้างรหัส", .Dock = DockStyle.Fill, .Padding = New Padding(22, 46, 22, 12)}
        Dim row1 As New FlowLayoutPanel With {.AutoSize = True, .BackColor = Theme.PanelC, .WrapContents = False}
        row1.Controls.AddRange(New Control() {btnRstDtc, btnRstInit})
        Dim note As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .MaximumSize = New Size(900, 0), .Margin = New Padding(2, 14, 2, 2),
                                    .Text = "ใช้งานได้จริง: ลบ DTC และปลุก ECU ใหม่ผ่าน K-line" & vbCrLf &
                                            "ยังไม่รองรับ (ไม่มีโปรโตคอลที่ยืนยันแล้ว จึงไม่เปิดให้กดเพื่อกันกล่องพัง): รีเซ็ตจำนวนครั้งการเขียน, รีเซ็ต TPS / self-learn, ปลดล็อก O2"}
        rst.Controls.Add(VBox(New Label With {.Text = "ต้องกด 'เชื่อมต่อ' ด้านบนก่อน", .AutoSize = True, .ForeColor = Theme.Warn, .Font = Theme.UiFont(11, True)}, row1, note,
                              New NeonButton With {.Text = "รีเซ็ตจำนวนครั้งเขียน (ยังไม่รองรับ)", .Width = 330, .Height = 46, .Enabled = False},
                              New NeonButton With {.Text = "รีเซ็ต TPS / Self-learn (ยังไม่รองรับ)", .Width = 330, .Height = 46, .Enabled = False}))
        pageReset.Controls.Add(rst)
        AddHandler btnRstDtc.Click, Sub()
                                        If MessageBox.Show(Me, "ลบรหัส DTC ทั้งหมดใน ECU?", "RESET", MessageBoxButtons.YesNo) = DialogResult.Yes Then
                                            RunOp("ลบ DTC", AddressOf DoDtcClear)
                                        End If
                                    End Sub
        AddHandler btnRstInit.Click, Sub() RunOp("อ่านข้อมูล ECU (ปลุกใหม่)", AddressOf DoReadId)
        opButtons.Add(btnRstDtc) : opButtons.Add(btnRstInit)

        ' ---- 06 KEY & DATA
        Dim kf As New NeonFrame With {.Title = "KEY & DATA — ข้อมูลกล่อง / คลังรหัส", .Dock = DockStyle.Fill, .Padding = New Padding(22, 46, 22, 12)}
        Dim kn As New Label With {.AutoSize = True, .ForeColor = Theme.DimC, .MaximumSize = New Size(900, 0), .Margin = New Padding(2, 14, 2, 2),
                                  .Text = "ฐานรหัสรุ่น (ECM ID / Part code) แก้ไขได้ที่ ROM & LOCK → เมนูไฟล์ / ฐานรุ่น" & vbCrLf &
                                          "Smart Key / รีโมท / EEPROM ยังไม่รองรับ (ยังไม่มีโปรโตคอลที่ยืนยันแล้ว)"}
        Dim ki As Label = MakeEcuInfoLabel()
        kf.Controls.Add(VBox(btnKeyId, ki, kn,
                             New NeonButton With {.Text = "Smart Key / รีโมท (ยังไม่รองรับ)", .Width = 330, .Height = 46, .Enabled = False}))
        pageKey.Controls.Add(kf)
        AddHandler btnKeyId.Click, Sub() RunOp("อ่านข้อมูล ECU", AddressOf DoReadId)
        opButtons.Add(btnKeyId)

        ' ---- 01 FLASH : แถบข้อมูล + ปุ่มวงกลม ENTER
        pageK.Controls.Add(infoK)
        AddHandler ringWrite.Click, Sub()
                                        If btnWriteGo.Enabled Then
                                            OnWriteClick(btnWriteGo, EventArgs.Empty)
                                        Else
                                            MessageBox.Show(Me, "เลือกไฟล์ในคลังทางซ้าย และติ๊กเช็คลิสต์ในการ์ด 'อัดไฟล์' ให้ครบก่อน")
                                        End If
                                    End Sub
    End Sub
End Class
