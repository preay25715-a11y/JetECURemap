' ============================================================================
'  Theme.vb  -  ธีมน้ำเงิน-ดำ + คอนโทรลวาดเอง
'  (การ์ดนีออน, ปุ่ม, ป้ายสถานะ, กราฟเส้น, แถบความเร็ว, จุดเลือกสี)
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Text
Imports System.Windows.Forms

Public Module Theme
    Public ReadOnly Bg As Color = Color.FromArgb(6, 10, 20)
    Public ReadOnly PanelC As Color = Color.FromArgb(10, 18, 34)
    Public ReadOnly Panel2C As Color = Color.FromArgb(14, 26, 48)
    Public Accent As Color = Color.FromArgb(0, 150, 255)        ' สีหลัก (เปลี่ยนได้ในหน้า SETTING)
    Public Accent2 As Color = Color.FromArgb(0, 220, 255)       ' สีรอง
    Public ReadOnly TextC As Color = Color.FromArgb(235, 242, 255)
    Public ReadOnly DimC As Color = Color.FromArgb(110, 130, 165)
    Public ReadOnly Good As Color = Color.FromArgb(40, 230, 120)
    Public ReadOnly Warn As Color = Color.FromArgb(255, 190, 40)
    Public ReadOnly Bad As Color = Color.FromArgb(255, 60, 70)

    ' ชุดธีมสี: ชื่อ, สีหลัก, สีรอง
    Public ReadOnly Palettes As Object()() = {
        New Object() {"น้ำเงิน", Color.FromArgb(0, 150, 255), Color.FromArgb(0, 220, 255)},
        New Object() {"ฟ้า", Color.FromArgb(40, 190, 255), Color.FromArgb(150, 235, 255)},
        New Object() {"ม่วง", Color.FromArgb(160, 80, 255), Color.FromArgb(210, 160, 255)},
        New Object() {"แดง", Color.FromArgb(255, 45, 60), Color.FromArgb(255, 130, 90)},
        New Object() {"เขียวนีออน", Color.FromArgb(40, 255, 60), Color.FromArgb(180, 255, 120)},
        New Object() {"ชมพู", Color.FromArgb(255, 70, 210), Color.FromArgb(255, 150, 230)}}

    Public Function NumFont(size As Single) As Font
        ' Bahnschrift มีใน Windows 10/11 ให้ลุคตัวเลขแนว Tech
        Dim f As New Font("Bahnschrift SemiBold", size, FontStyle.Regular)
        If f.Name <> "Bahnschrift SemiBold" Then f = New Font("Segoe UI", size, FontStyle.Bold)
        Return f
    End Function

    Public Function UiFont(size As Single, Optional bold As Boolean = False) As Font
        Return New Font("Segoe UI", size, If(bold, FontStyle.Bold, FontStyle.Regular))
    End Function

    Public Function RoundRect(r As RectangleF, radius As Single) As GraphicsPath
        Dim p As New GraphicsPath()
        Dim d = Math.Max(1.0F, Math.Min(radius * 2, Math.Min(r.Width, r.Height)))
        p.AddArc(r.X, r.Y, d, d, 180, 90)
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90)
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90)
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90)
        p.CloseFigure()
        Return p
    End Function

    ' วาดกรอบเรืองแสง
    Public Sub DrawGlowBorder(g As Graphics, r As RectangleF, radius As Single, c As Color)
        For i = 4 To 1 Step -1
            Using pen As New Pen(Color.FromArgb(18 * (5 - i), c), i * 2.2F)
                Using path = RoundRect(r, radius)
                    g.DrawPath(pen, path)
                End Using
            End Using
        Next
        Using pen As New Pen(c, 1.6F)
            Using path = RoundRect(r, radius)
                g.DrawPath(pen, path)
            End Using
        End Using
    End Sub

    Private Function Lerp(stops As Color(), t As Double) As Color
        t = Math.Max(0, Math.Min(1, t))
        Dim pos = t * (stops.Length - 1)
        Dim i = Math.Min(CInt(Math.Floor(pos)), stops.Length - 2)
        Dim f = pos - i
        Dim a = stops(i), b = stops(i + 1)
        Return Mix(a, b, f)
    End Function

    ' heatmap น้ำเงิน -> ฟ้า -> เขียว -> เหลือง -> ส้ม -> แดง
    Public Function HeatColor(t As Double) As Color
        Return Lerp({Color.FromArgb(40, 70, 220), Color.FromArgb(0, 190, 230), Color.FromArgb(40, 210, 110),
                     Color.FromArgb(240, 220, 50), Color.FromArgb(245, 120, 30), Color.FromArgb(230, 40, 50)}, t)
    End Function

    ' เขียว -> เหลือง -> แดง (แถบรอบ/ความเร็ว)
    Public Function GreenRed(t As Double) As Color
        Return Lerp({Color.FromArgb(40, 230, 110), Color.FromArgb(200, 225, 50), Color.FromArgb(255, 170, 30), Color.FromArgb(240, 50, 50)}, t)
    End Function

    ' สี AFR: 11.5 รวย(แดง) -> 14.7 (เขียว) -> 16.5 บาง(น้ำเงิน)
    Public Function AfrColor(afr As Double) As Color
        If afr <= 14.7 Then
            Return Lerp({Color.FromArgb(200, 40, 60), Color.FromArgb(215, 110, 40), Color.FromArgb(190, 180, 50), Color.FromArgb(40, 190, 110)},
                        (afr - 11.5) / (14.7 - 11.5))
        End If
        Return Lerp({Color.FromArgb(40, 190, 110), Color.FromArgb(30, 150, 200), Color.FromArgb(60, 70, 210)}, (afr - 14.7) / (16.5 - 14.7))
    End Function

    Public Function Mix(a As Color, b As Color, t As Double) As Color
        ' ต้องแปลงเป็น Integer ก่อนลบ (Byte - Byte ใน VB ติดลบไม่ได้ จะ Overflow)
        Dim ar As Integer = a.R, ag As Integer = a.G, ab As Integer = a.B
        Dim br As Integer = b.R, bg As Integer = b.G, bb As Integer = b.B
        Return Color.FromArgb(Clamp255(ar + (br - ar) * t), Clamp255(ag + (bg - ag) * t), Clamp255(ab + (bb - ab) * t))
    End Function

    Private Function Clamp255(v As Double) As Integer
        If Double.IsNaN(v) Then Return 0
        Return CInt(Math.Max(0, Math.Min(255, Math.Round(v))))
    End Function

    Public Sub Smooth(g As Graphics)
        g.SmoothingMode = SmoothingMode.AntiAlias
        g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit
    End Sub
End Module

Public Class DbControl
    Inherits Control
    Public Sub New()
        SetStyle(ControlStyles.AllPaintingInWmPaint Or ControlStyles.OptimizedDoubleBuffer Or
                 ControlStyles.UserPaint Or ControlStyles.ResizeRedraw, True)
        BackColor = Theme.Bg
    End Sub
End Class

' ---------------------------------------------------------------- การ์ดค่าสด
Public Class NeonCard
    Inherits DbControl

    Public Property Title As String = "RPM"
    Public Property Unit As String = ""
    Public Property ValueText As String = "--"
    Public Property ValueColor As Color = Theme.TextC
    Public Property Border As Color = Color.Empty          ' Empty = ใช้สีธีม
    Public Property BarPercent As Double = -1               ' -1 = ไม่แสดงแถบ
    Public Property MinText As String = ""
    Public Property MaxText As String = ""
    Public Property Alarm As Boolean = False

    Public Sub New()
        Margin = New Padding(7)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Bg)
        Dim r As New RectangleF(5, 5, Width - 11, Height - 11)
        If r.Width < 20 OrElse r.Height < 20 Then Return
        Dim bc = If(Alarm, Theme.Bad, If(Border.IsEmpty, Theme.Accent, Border))
        Using br As New LinearGradientBrush(r, Theme.Mix(Theme.Panel2C, bc, 0.08), Theme.PanelC, 90.0F)
            Using p = Theme.RoundRect(r, 14)
                g.FillPath(br, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 14, bc)
        Using b As New SolidBrush(bc)
            g.FillRectangle(b, r.X + 22, r.Y - 1, 60, 4)
        End Using

        Using f = Theme.NumFont(10.5F), b As New SolidBrush(If(Border.IsEmpty, Theme.DimC, bc))
            g.DrawString(Title.ToUpper(), f, b, r.X + 18, r.Y + 12)
            Dim us = g.MeasureString(Unit, f)
            g.DrawString(Unit, f, b, r.Right - us.Width - 16, r.Y + 12)
        End Using

        Dim hasBar = BarPercent >= 0
        Dim hasMM = (MinText <> "" OrElse MaxText <> "")
        Dim vs As Single = Math.Max(12, Math.Min(r.Height * If(hasBar AndAlso hasMM, 0.28F, 0.36F), r.Width * 0.18F))
        Dim vc = If(Alarm, Theme.Bad, ValueColor)
        Using f = Theme.NumFont(vs), b As New SolidBrush(vc)
            Dim sz = g.MeasureString(ValueText, f)
            Dim shift As Single = If(hasBar AndAlso hasMM, -16, If(hasBar OrElse hasMM, -6, 4))
            Dim cy = r.Y + r.Height / 2 - sz.Height / 2 + shift
            Dim cx = r.X + (r.Width - sz.Width) / 2
            Using gb As New SolidBrush(Color.FromArgb(45, vc))
                g.DrawString(ValueText, f, gb, cx + 1, cy + 2)
            End Using
            g.DrawString(ValueText, f, b, cx, cy)
        End Using

        If hasBar Then
            Dim n = 20
            Dim gap = 3.0F
            Dim bw = (r.Width - 36 - gap * (n - 1)) / n
            Dim lit = CInt(Math.Round(BarPercent * n))
            Dim by = r.Bottom - If(hasMM, 50, 24)
            For i = 0 To n - 1
                Dim c = If(i < lit, If(Border.IsEmpty AndAlso ValueColor = Theme.TextC, Theme.GreenRed(i / CDbl(n - 1)), vc), Color.FromArgb(30, 40, 60))
                Using b As New SolidBrush(c)
                    Using p = Theme.RoundRect(New RectangleF(r.X + 18 + i * (bw + gap), by, bw, 11), 3)
                        g.FillPath(b, p)
                    End Using
                End Using
            Next
        End If
        If hasMM Then
            Using f = Theme.UiFont(11), bmin As New SolidBrush(Theme.Accent2), bmax As New SolidBrush(Theme.Bad)
                g.DrawString("▼ " & MinText, f, bmin, r.X + 16, r.Bottom - 32)
                Dim s = "▲ " & MaxText
                g.DrawString(s, f, bmax, r.Right - g.MeasureString(s, f).Width - 14, r.Bottom - 32)
            End Using
        End If
    End Sub
End Class

' -------------------------------------------------------------------- ปุ่ม
Public Class NeonButton
    Inherits DbControl

    Public Property Selected As Boolean = False
    Public Property Glow As Color = Color.Empty       ' Empty = ใช้สีธีม
    Public Sub Press()
        OnClick(EventArgs.Empty)
    End Sub
    Private hover As Boolean

    Public Sub New()
        ForeColor = Theme.TextC
        Font = Theme.UiFont(11, True)
        Cursor = Cursors.Hand
        Size = New Size(120, 44)
        Margin = New Padding(5)
    End Sub

    Protected Overrides Sub OnMouseEnter(e As EventArgs)
        hover = True : Invalidate() : MyBase.OnMouseEnter(e)
    End Sub
    Protected Overrides Sub OnMouseLeave(e As EventArgs)
        hover = False : Invalidate() : MyBase.OnMouseLeave(e)
    End Sub
    Protected Overrides Sub OnEnabledChanged(e As EventArgs)
        Invalidate() : MyBase.OnEnabledChanged(e)
    End Sub
    Protected Overrides Sub OnTextChanged(e As EventArgs)
        Invalidate() : MyBase.OnTextChanged(e)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim gc = If(Glow.IsEmpty, Theme.Accent, Glow)
        Dim r As New RectangleF(4, 4, Width - 9, Height - 9)
        Dim fill = If(Selected, Color.FromArgb(80, gc), If(hover, Color.FromArgb(35, gc), Theme.PanelC))
        Using b As New SolidBrush(fill)
            Using p = Theme.RoundRect(r, 9)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 9, If(Enabled, gc, Color.FromArgb(50, 60, 80)))
        TextRenderer.DrawText(g, Text, Font, Rectangle.Round(r), If(Enabled, ForeColor, Theme.DimC),
                              TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
    End Sub
End Class

' ------------------------------------------------------------- ป้ายสถานะ
Public Class StatusPill
    Inherits DbControl

    Public Property DotColor As Color = Theme.Bad

    Public Sub New()
        ForeColor = Theme.TextC
        Font = Theme.NumFont(10)
        Size = New Size(124, 36)
        Margin = New Padding(4, 14, 4, 4)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim r As New RectangleF(1, 1, Width - 3, Height - 3)
        Using b As New SolidBrush(Theme.PanelC), pen As New Pen(Color.FromArgb(40, 60, 90))
            Using p = Theme.RoundRect(r, r.Height / 2 - 1)
                g.FillPath(b, p) : g.DrawPath(pen, p)
            End Using
        End Using
        Using gb As New SolidBrush(Color.FromArgb(70, DotColor)), b As New SolidBrush(DotColor)
            g.FillEllipse(gb, 10, Height / 2.0F - 9, 18, 18)
            g.FillEllipse(b, 14, Height / 2.0F - 5, 10, 10)
        End Using
        TextRenderer.DrawText(g, Text, Font, New Rectangle(32, 0, Width - 36, Height), ForeColor,
                              TextFormatFlags.VerticalCenter Or TextFormatFlags.Left)
    End Sub
End Class

' ------------------------------------------------------------------- กราฟเส้น
Public Class LiveChart
    Inherits DbControl

    Public Class Series
        Public Name As String
        Public Col As Color
        Public Min As Double
        Public Max As Double
        Public Data As New List(Of Double)
    End Class

    Public ReadOnly SeriesList As New List(Of Series)
    Public Property Capacity As Integer = 300

    Public Function AddSeries(name As String, c As Color, min As Double, max As Double) As Series
        Dim s As New Series With {.Name = name, .Col = c, .Min = min, .Max = max}
        SeriesList.Add(s)
        Return s
    End Function

    Public Sub Push(s As Series, v As Double)
        s.Data.Add(v)
        If s.Data.Count > Capacity Then s.Data.RemoveAt(0)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Bg)
        Dim r As New RectangleF(5, 5, Width - 11, Height - 11)
        If r.Width < 50 OrElse r.Height < 80 Then Return
        Using b As New SolidBrush(Theme.PanelC)
            Using p = Theme.RoundRect(r, 14)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 14, Theme.Accent)
        Dim plot As New RectangleF(r.X + 20, r.Y + 40, r.Width - 40, r.Height - 60)
        Using pen As New Pen(Color.FromArgb(28, 40, 64))
            For i = 0 To 4
                Dim y = plot.Y + plot.Height * i / 4
                g.DrawLine(pen, plot.X, y, plot.Right, y)
            Next
        End Using
        Dim lx = r.X + 20
        Using f = Theme.NumFont(10)
            For Each s In SeriesList
                Using b As New SolidBrush(s.Col)
                    g.FillRectangle(b, lx, r.Y + 18, 14, 4)
                    g.DrawString(s.Name, f, b, lx + 18, r.Y + 10)
                End Using
                lx += 90
            Next
        End Using
        For Each s In SeriesList
            If s.Data.Count < 2 Then Continue For
            Dim pts As New List(Of PointF)
            Dim n = s.Data.Count
            For i = 0 To n - 1
                Dim x = plot.Right - (n - 1 - i) * plot.Width / (Capacity - 1)
                Dim t = (s.Data(i) - s.Min) / (s.Max - s.Min)
                t = Math.Max(0, Math.Min(1, t))
                pts.Add(New PointF(CSng(x), CSng(plot.Bottom - t * plot.Height)))
            Next
            Using glow As New Pen(Color.FromArgb(50, s.Col), 7), pen As New Pen(s.Col, 2.2F)
                g.DrawLines(glow, pts.ToArray())
                g.DrawLines(pen, pts.ToArray())
            End Using
        Next
    End Sub
End Class

' ------------------------------------------------------- แถบความเร็ว (DRAG)
Public Class SpeedBar
    Inherits DbControl
    Public Property Value As Double
    Public Property MaxValue As Double = 240

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Bg)
        Dim r As New RectangleF(5, 5, Width - 11, Height - 11)
        If r.Width < 100 Then Return
        Using b As New SolidBrush(Theme.PanelC)
            Using p = Theme.RoundRect(r, 14)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 14, Theme.Accent)
        Dim txtW = 230.0F
        Dim area As New RectangleF(r.X + 22, r.Y + 16, r.Width - txtW - 40, r.Height - 50)
        Dim n = 48, gap = 4.0F
        Dim bw = (area.Width - gap * (n - 1)) / n
        Dim lit = CInt(Math.Round(Math.Min(1, Value / MaxValue) * n))
        For i = 0 To n - 1
            Using b As New SolidBrush(If(i < lit, Theme.GreenRed(i / CDbl(n - 1)), Color.FromArgb(32, 40, 58)))
                Using p = Theme.RoundRect(New RectangleF(area.X + i * (bw + gap), area.Y, bw, area.Height), 3)
                    g.FillPath(b, p)
                End Using
            End Using
        Next
        Using f = Theme.NumFont(11), b As New SolidBrush(Theme.DimC)
            For v = 0 To CInt(MaxValue) Step 40
                Dim x = area.X + CSng(v / MaxValue) * area.Width
                g.DrawString(v.ToString(), f, b, x - 8, area.Bottom + 4)
            Next
        End Using
        Using f = Theme.NumFont(30), b As New SolidBrush(Theme.TextC)
            Dim s = $"{Value:0} KM/H"
            Dim sz = g.MeasureString(s, f)
            g.DrawString(s, f, b, r.Right - sz.Width - 16, r.Y + (r.Height - sz.Height) / 2)
        End Using
    End Sub
End Class

' ---------------------------------------------------- จุดเลือกสีธีม (SETTING)
Public Class ColorDot
    Inherits DbControl
    Public Property DotColor As Color
    Public Property Checked As Boolean

    Public Sub New()
        Size = New Size(96, 116)
        Cursor = Cursors.Hand
        Margin = New Padding(6)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(BackColor)
        Dim d = 72.0F
        Dim x = (Width - d) / 2, y = 6.0F
        Using gb As New SolidBrush(Color.FromArgb(60, DotColor))
            g.FillEllipse(gb, x - 6, y - 6 + 6, d + 12, d + 12 - 12)
        End Using
        Using b As New SolidBrush(DotColor)
            g.FillEllipse(b, x, y, d, d)
        End Using
        If Checked Then
            Using pen As New Pen(Color.White, 4)
                g.DrawEllipse(pen, x + 2, y + 2, d - 4, d - 4)
            End Using
            Using pen As New Pen(Color.Black, 5) With {.StartCap = LineCap.Round, .EndCap = LineCap.Round}
                g.DrawLines(pen, {New PointF(x + d * 0.3F, y + d * 0.52F), New PointF(x + d * 0.45F, y + d * 0.66F), New PointF(x + d * 0.72F, y + d * 0.36F)})
            End Using
        End If
        TextRenderer.DrawText(g, Text, Theme.UiFont(11, Checked), New Rectangle(0, CInt(y + d + 8), Width, 26),
                              If(Checked, Theme.TextC, Theme.DimC), TextFormatFlags.HorizontalCenter)
    End Sub
End Class

' ------------------------------------------------------------ แถบความคืบหน้า
Public Class NeonProgress
    Inherits DbControl
    Public Property Value As Double

    Public Sub New()
        Height = 34
    End Sub

    Protected Overrides Sub OnTextChanged(e As EventArgs)
        Invalidate() : MyBase.OnTextChanged(e)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(If(Parent IsNot Nothing, Parent.BackColor, Theme.Bg))
        Dim r As New RectangleF(2, 4, Width - 5, Height - 9)
        If r.Width < 20 OrElse r.Height < 6 Then Return
        Using b As New SolidBrush(Color.FromArgb(20, 30, 52))
            Using p = Theme.RoundRect(r, 8)
                g.FillPath(b, p)
            End Using
        End Using
        If Value > 0 Then
            Dim fr As New RectangleF(r.X, r.Y, CSng(Math.Max(16, r.Width * Math.Min(1, Value))), r.Height)
            Using b As New LinearGradientBrush(fr, Theme.Accent, Theme.Accent2, 0.0F)
                Using p = Theme.RoundRect(fr, 8)
                    g.FillPath(b, p)
                End Using
            End Using
        End If
        Theme.DrawGlowBorder(g, r, 8, Theme.Accent)
        TextRenderer.DrawText(g, Text, Theme.UiFont(10, True), Rectangle.Round(r), Theme.TextC,
                              TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
    End Sub
End Class
