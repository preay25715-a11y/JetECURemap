' ============================================================================
'  MainForm.Kline.vb  -  หน้า FLASH ใหม่ (v1.3.0): ศูนย์ควบคุมหน้าเดียว
'  [ คลังไฟล์ ]  [ ⬇ ดูดไฟล์ (READ) ]  [ ⚡ อัดไฟล์ (WRITE) ]   + แท็บ Hex / Checksum
'  แถบข้อมูลกล่อง 5 ช่อง (ECU ID / BIN ID / รหัสกล่อง / ไฟล์ / ตำแหน่งเริ่มเขียน) อยู่ด้านบนสุด (ดู MainForm.Modules.vb)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private kTabs As New List(Of NeonButton)
    Private kPanels As New List(Of Panel)
    Private pageHome As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = True}

    Private Sub BuildKline()
        Dim host As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg}
        Dim tabs As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 54, .BackColor = Theme.Bg, .Padding = New Padding(4, 6, 0, 0)}
        Dim names = New String() {"⬇ ดูด  /  ⚡ อัด", "Hex / Checksum"}

        ' ---- แท็บ 2: Hex viewer
        Dim hexFrame As New NeonFrame With {.Title = "Hex viewer · Checksum (แก้เอง หรือ AUTO)", .Dock = DockStyle.Fill}
        hexFrame.Controls.Add(BuildToolHex())
        pageHexK.Controls.Add(hexFrame)
        pageHexK.Visible = False

        ' ---- แท็บ 1: ศูนย์ควบคุม 3 คอลัมน์ (คลังไฟล์ | ดูด | อัด)
        Dim cols = MakeGrid({25, 37.5F, 37.5F}, {100})
        cols.Controls.Add(MakeLibraryFrame("คลังไฟล์ .bin  (คลิกเลือก · ดับเบิลคลิก = เปิดใน TUNE)", lstWrite), 0, 0)
        cols.Controls.Add(fReadCard, 1, 0)
        cols.Controls.Add(fWriteCard, 2, 0)
        pageHome.Controls.Add(cols)

        Dim pgs = New Panel() {pageHome, pageHexK}
        For i = 0 To pgs.Length - 1
            Dim idx = i
            Dim b As New NeonButton With {.Text = names(i), .Width = 220, .Height = 42, .Selected = (i = 0)}
            kTabs.Add(b) : tabs.Controls.Add(b)
            kPanels.Add(pgs(i)) : host.Controls.Add(pgs(i))
            AddHandler b.Click, Sub()
                                    For k = 0 To kPanels.Count - 1
                                        kPanels(k).Visible = (k = idx)
                                        kTabs(k).Selected = (k = idx) : kTabs(k).Invalidate()
                                    Next
                                    RefreshFileCard()
                                    If idx = 1 AndAlso hexData Is Nothing Then
                                        Dim f = SelectedLibFile()
                                        If f IsNot Nothing Then LoadHex(f)
                                    End If
                                End Sub
        Next
        host.Controls.Add(tabs)
        pageK.Controls.Add(host)
    End Sub
End Class
