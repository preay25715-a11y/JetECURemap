' ============================================================================
'  MainForm.Live.vb  -  หมวด 03 แท็บ "ข้อมูลสด": แสดงเฉพาะค่าที่อ่านได้จริงผ่านสาย K-line (ตาราง 0x11 / 0x13)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Linq
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private pageLive As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg, .Visible = True}
    Private liveCards As New Dictionary(Of String, NeonCard)
    Private lblLiveState As New Label With {.Dock = DockStyle.Top, .Height = 32, .ForeColor = Theme.DimC, .BackColor = Theme.Bg,
                                            .Font = Theme.UiFont(11, True), .TextAlign = ContentAlignment.MiddleLeft, .Padding = New Padding(8, 0, 0, 0)}
    Private lblLiveRaw As New Label With {.Dock = DockStyle.Bottom, .Height = 46, .ForeColor = Theme.DimC, .BackColor = Theme.Bg,
                                          .Font = New Font("Consolas", 9.5F), .Padding = New Padding(8, 4, 8, 0)}

    Private Sub BuildLive()
        Dim g = MakeGrid({33.3F, 33.3F, 33.4F}, {33.3F, 33.3F, 33.4F})
        Dim defs = New Object()() {
            New Object() {"RPM", "RPM", "rpm", 0.0, 12000.0}, New Object() {"TPS", "TPS", "%", 0.0, 100.0}, New Object() {"SPD", "ความเร็ว", "km/h", 0.0, 200.0},
            New Object() {"ECT", "อุณหภูมิเครื่อง (ECT)", "°C", 0.0, 130.0}, New Object() {"IAT", "อุณหภูมิอากาศ (IAT)", "°C", -20.0, 80.0}, New Object() {"MAP", "MAP", "kPa", 0.0, 110.0},
            New Object() {"BATT", "แบตเตอรี่", "V", 10.0, 15.0}, New Object() {"INJ", "หัวฉีด (INJ)", "ms", 0.0, 12.0}, New Object() {"IGN", "องศาไฟ (IGN)", "°BTDC", 0.0, 50.0}}
        For Each d In defs
            Dim c As New NeonCard With {.Title = CStr(d(1)), .Unit = CStr(d(2)), .Dock = DockStyle.Fill, .ValueText = "—", .BarPercent = 0}
            liveCards(CStr(d(0))) = c
            g.Controls.Add(c)
        Next
        pageLive.Controls.Add(g)
        pageLive.Controls.Add(lblLiveRaw)
        pageLive.Controls.Add(lblLiveState)
        g.BringToFront()
        Dim t As New System.Windows.Forms.Timer With {.Interval = 120}
        AddHandler t.Tick, AddressOf OnLiveTick
        t.Start()
    End Sub

    Private Sub SetLive(key As String, v As Double, ok As Boolean, fmt As String, mn As Double, mx As Double)
        Dim c = liveCards(key)
        If ok Then
            c.ValueText = v.ToString(fmt)
            c.BarPercent = Math.Max(0, Math.Min(1, (v - mn) / (mx - mn)))
        Else
            c.ValueText = "—" : c.BarPercent = 0
        End If
        c.Invalidate()
    End Sub

    Private Sub OnLiveTick(sender As Object, e As EventArgs)
        If Not pageLive.Visible Then Return
        If Not connected Then
            lblLiveState.Text = "ยังไม่ได้เชื่อมต่อ ECU — เสียบสาย K-line แล้วกด 'เชื่อมต่อ' ที่แถบด้านบน"
            lblLiveState.ForeColor = Theme.DimC
            For Each k In liveCards.Keys.ToList() : SetLive(k, 0, False, "0", 0, 1) : Next
            lblLiveRaw.Text = ""
            Return
        End If
        If busy Then
            lblLiveState.Text = "กำลังทำงานอื่นอยู่ (ดูด/อัด/สแกน) — ข้อมูลสดหยุดชั่วคราว"
            lblLiveState.ForeColor = Theme.Warn
            Return
        End If
        Dim L = live
        If L Is Nothing OrElse Not L.Valid Then
            lblLiveState.Text = "เชื่อมต่อแล้ว แต่ยังไม่ได้ข้อมูลสด — ลองบิดกุญแจ ON / เปิดสวิตช์ RUN"
            lblLiveState.ForeColor = Theme.Warn
            Return
        End If
        lblLiveState.Text = "กำลังอ่านข้อมูลสดจาก ECU ผ่านสาย K-line"
        lblLiveState.ForeColor = Theme.Good
        SetLive("RPM", L.Rpm, True, "0", 0, 12000)
        SetLive("TPS", L.Tps, True, "0.0", 0, 100)
        SetLive("SPD", L.Speed, True, "0", 0, 200)
        SetLive("ECT", L.Ect, True, "0", 0, 130)
        SetLive("IAT", L.Iat, True, "0", -20, 80)
        SetLive("MAP", L.Map, True, "0", 0, 110)
        SetLive("BATT", L.Batt, True, "0.0", 10, 15)
        SetLive("INJ", L.Inj, L.HasInj, "0.00", 0, 12)
        SetLive("IGN", L.Ign, L.HasInj, "0.0", 0, 50)
        Dim raw = ecu.LastTable11
        If raw IsNot Nothing Then lblLiveRaw.Text = "ตาราง 0x11 (ดิบ): " & HondaKLine.ToHex(raw)
    End Sub
End Class
