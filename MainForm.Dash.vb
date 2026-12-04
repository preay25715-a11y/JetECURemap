' ============================================================================
'  MainForm.Dash.vb  -  หน้า DASH : GAUGE / GRID / GRAPH / DRAG LOG
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class MainForm

    Private Class CardBind
        Public Card As NeonCard
        Public Key As String
        Public Bar As Boolean
        Public MinMax As Boolean
    End Class

    ' key -> {ชื่อ, หน่วย, รูปแบบตัวเลข, ค่าต่ำสุดของแถบ, ค่าสูงสุดของแถบ}
    Private Shared ReadOnly Meta As New Dictionary(Of String, Object()) From {
        {"RPM", New Object() {"RPM", "rpm", "0", 0.0, 12000.0}},
        {"TPS", New Object() {"TPS", "%", "0.0", 0.0, 100.0}},
        {"SPD", New Object() {"SPD", "km/h", "0", 0.0, 200.0}},
        {"AFR", New Object() {"AFR", "", "0.0", 18.0, 10.0}},
        {"ECT", New Object() {"W.TEMP", "°C", "0", 0.0, 130.0}},
        {"EOT", New Object() {"EOT", "°C", "0", 0.0, 150.0}},
        {"IAT", New Object() {"IAT", "°C", "0", 0.0, 80.0}},
        {"BATT", New Object() {"BATT", "V", "0.0", 10.0, 15.0}},
        {"INJ", New Object() {"INJ", "ms", "0.00", 0.0, 12.0}},
        {"IGN", New Object() {"IGN", "°BTDC", "0.0", 0.0, 50.0}},
        {"MAP", New Object() {"MAP", "kPa", "0", 0.0, 110.0}},
        {"O2", New Object() {"O2", "V", "0.00", 0.0, 1.0}},
        {"STFT", New Object() {"STFT", "", "0.000", 0.8, 1.2}},
        {"LTFT", New Object() {"LTFT", "", "0.000", 0.8, 1.2}}}

    Private binds As New List(Of CardBind)
    Private dashViews As New List(Of Control)
    Private dashBtns As New List(Of NeonButton)
    Private minV As New Dictionary(Of String, Double)
    Private maxV As New Dictionary(Of String, Double)

    Private gauge As New SpeedoGauge With {.Dock = DockStyle.Fill}
    Private chart As New LiveChart With {.Dock = DockStyle.Fill}
    Private sRpm, sTps, sSpd, sAfr As LiveChart.Series

    ' ---------------------------------------------------------------- สร้าง
    Private Function MakeCard(key As String, Optional bar As Boolean = False, Optional mm As Boolean = False,
                              Optional valueColor As Object = Nothing, Optional border As Object = Nothing) As NeonCard
        Dim m = Meta(key)
        Dim c As New NeonCard With {.Title = CStr(m(0)), .Unit = CStr(m(1)), .Dock = DockStyle.Fill,
                                    .BarPercent = If(bar, 0, -1)}
        If valueColor IsNot Nothing Then c.ValueColor = CType(valueColor, Color)
        If border IsNot Nothing Then c.Border = CType(border, Color)
        If mm Then c.MinText = "-" : c.MaxText = "-"
        binds.Add(New CardBind With {.Card = c, .Key = key, .Bar = bar, .MinMax = mm})
        Return c
    End Function

    Private Shared Function MakeGrid(colsPct As Single(), rowsPct As Single()) As TableLayoutPanel
        Dim t As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = colsPct.Length, .RowCount = rowsPct.Length,
                                            .BackColor = Theme.Bg, .Margin = New Padding(0)}
        For Each p In colsPct : t.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, p)) : Next
        For Each p In rowsPct : t.RowStyles.Add(New RowStyle(SizeType.Percent, p)) : Next
        Return t
    End Function

    Private Sub BuildDash()
        ' ---- GAUGE
        Dim vGauge = MakeGrid({27, 46, 27}, {100})
        Dim gl = MakeGrid({100}, {33.3F, 33.3F, 33.4F})
        gl.Controls.Add(MakeCard("TPS", True, False, Theme.Accent))
        gl.Controls.Add(MakeCard("AFR", True, False, Theme.Good))
        gl.Controls.Add(MakeCard("IGN"))
        Dim gc = MakeGrid({100}, {72, 28})
        gc.Controls.Add(gauge)
        gc.Controls.Add(MakeCard("RPM", True, True))
        Dim gr = MakeGrid({100}, {25, 25, 25, 25})
        gr.Controls.Add(MakeCard("EOT"))
        gr.Controls.Add(MakeCard("STFT"))
        gr.Controls.Add(MakeCard("LTFT"))
        gr.Controls.Add(MakeCard("INJ"))
        vGauge.Controls.Add(gl, 0, 0) : vGauge.Controls.Add(gc, 1, 0) : vGauge.Controls.Add(gr, 2, 0)

        ' ---- GRID 4x3
        Dim vGrid = MakeGrid({25, 25, 25, 25}, {33.3F, 33.3F, 33.4F})
        vGrid.Controls.Add(MakeCard("TPS", True, False, Theme.Accent))
        vGrid.Controls.Add(MakeCard("ECT"))
        vGrid.Controls.Add(MakeCard("BATT", False, False, Theme.Bad))
        vGrid.Controls.Add(MakeCard("AFR", True, False, Theme.Good))
        vGrid.Controls.Add(MakeCard("INJ"))
        vGrid.Controls.Add(MakeCard("IGN"))
        vGrid.Controls.Add(MakeCard("RPM", True))
        vGrid.Controls.Add(MakeCard("MAP"))
        vGrid.Controls.Add(MakeCard("SPD"))
        vGrid.Controls.Add(MakeCard("EOT"))
        vGrid.Controls.Add(MakeCard("IAT"))
        vGrid.Controls.Add(MakeCard("O2"))

        ' ---- GRAPH
        Dim vGraph As New Panel With {.Dock = DockStyle.Fill, .BackColor = Theme.Bg}
        Dim top = MakeGrid({25, 25, 25, 25}, {100})
        top.Dock = DockStyle.Top : top.Height = 190
        top.Controls.Add(MakeCard("RPM", False, True, Nothing, Theme.Bad))
        top.Controls.Add(MakeCard("TPS", False, True, Nothing, Color.FromArgb(60, 110, 255)))
        top.Controls.Add(MakeCard("SPD", False, True, Nothing, Theme.Good))
        top.Controls.Add(MakeCard("AFR", False, True, Nothing, Theme.Warn))
        sRpm = chart.AddSeries("RPM", Theme.Bad, 0, 12000)
        sTps = chart.AddSeries("TPS", Color.FromArgb(60, 110, 255), 0, 100)
        sSpd = chart.AddSeries("SPD", Theme.Good, 0, 160)
        sAfr = chart.AddSeries("AFR", Theme.Warn, 10, 18)
        vGraph.Controls.Add(chart)
        vGraph.Controls.Add(top)

        ' ---- แถบเลือกมุมมอง
        Dim bar As New FlowLayoutPanel With {.Dock = DockStyle.Bottom, .Height = 50, .BackColor = Theme.Bg}
        Dim names = {"GAUGE", "GRID", "GRAPH"}
        Dim views As Control() = {vGauge, vGrid, vGraph}
        For i = 0 To names.Length - 1
            Dim idx = i
            Dim b As New NeonButton With {.Text = names(i), .Width = 100, .Height = 40}
            AddHandler b.Click, Sub() SetDashView(idx)
            dashBtns.Add(b)
            bar.Controls.Add(b)
            views(i).Visible = False
            dashViews.Add(views(i))
        Next
        bar.Controls.Add(Lbl("ค่าสดจาก ECU • AFR ต้องมี Wideband (ตั้งในหน้า SETTING)"))

        For Each v In views : pageDash.Controls.Add(v) : Next
        pageDash.Controls.Add(bar)
        SetDashView(0)
    End Sub

    Private Sub SetDashView(idx As Integer)
        For i = 0 To dashViews.Count - 1
            dashViews(i).Visible = (i = idx)
            dashBtns(i).Selected = (i = idx)
            dashBtns(i).Invalidate()
        Next
    End Sub


    ' ---------------------------------------------------------------- อัปเดต
    Private Sub ResetMinMax()
        minV.Clear() : maxV.Clear()
    End Sub

    Private Shared Function GetVal(L As LiveData, key As String) As Double
        Select Case key
            Case "RPM" : Return L.Rpm
            Case "TPS" : Return L.Tps
            Case "SPD" : Return L.Speed
            Case "AFR" : Return L.Afr
            Case "ECT" : Return L.Ect
            Case "EOT" : Return L.Eot
            Case "IAT" : Return L.Iat
            Case "BATT" : Return L.Batt
            Case "INJ" : Return L.Inj
            Case "IGN" : Return L.Ign
            Case "MAP" : Return L.Map
            Case "O2" : Return L.O2
            Case "STFT" : Return L.Stft
            Case "LTFT" : Return L.Ltft
        End Select
        Return Double.NaN
    End Function

    Private Function IsAlarm(key As String, v As Double) As Boolean
        Select Case key
            Case "RPM" : Return v >= numShift.Value
            Case "ECT", "EOT" : Return v >= numTemp.Value
            Case "BATT" : Return v < 11.8
        End Select
        Return False
    End Function

    Private Sub UpdateDash(L As LiveData, dt As Double)
        For Each k In Meta.Keys
            Dim v = GetVal(L, k)
            If Double.IsNaN(v) Then Continue For
            If Not minV.ContainsKey(k) OrElse v < minV(k) Then minV(k) = v
            If Not maxV.ContainsKey(k) OrElse v > maxV(k) Then maxV(k) = v
        Next

        If Not pageDash.Visible Then Return

        For Each b In binds
            If Not b.Card.Parent.Visible OrElse Not IsShown(b.Card) Then Continue For
            Dim m = Meta(b.Key)
            Dim fmt = CStr(m(2))
            Dim v = GetVal(L, b.Key)
            b.Card.ValueText = If(Double.IsNaN(v), "--", v.ToString(fmt))
            If b.Bar Then
                Dim lo = CDbl(m(3)), hi = CDbl(m(4))
                b.Card.BarPercent = If(Double.IsNaN(v), 0, Math.Max(0, Math.Min(1, (v - lo) / (hi - lo))))
                If b.Key = "RPM" Then b.Card.BarPercent = Math.Max(0, Math.Min(1, v / CDbl(numShift.Value)))
            End If
            If b.MinMax AndAlso minV.ContainsKey(b.Key) Then
                b.Card.MinText = minV(b.Key).ToString(fmt)
                b.Card.MaxText = maxV(b.Key).ToString(fmt)
            End If
            b.Card.Alarm = Not Double.IsNaN(v) AndAlso IsAlarm(b.Key, v)
            b.Card.Invalidate()
        Next

        If dashViews(0).Visible Then
            gauge.Rpm = L.Rpm : gauge.Speed = L.Speed
            gauge.RedRpm = CDbl(numShift.Value)
            gauge.Invalidate()
        End If
        If dashViews(2).Visible Then
            chart.Push(sRpm, L.Rpm) : chart.Push(sTps, L.Tps) : chart.Push(sSpd, L.Speed)
            chart.Push(sAfr, If(Double.IsNaN(L.Afr), 14.7, L.Afr))
            chart.Invalidate()
        End If
    End Sub

    Private Shared Function IsShown(c As Control) As Boolean
        Dim p = c
        While p IsNot Nothing
            If Not p.Visible Then Return False
            p = p.Parent
        End While
        Return True
    End Function

    ' ---------------------------------------------------------------- DRAG

End Class
