' ============================================================================
'  Theme.vb  -  ธีมน้ำเงินเข้มแบบเดียวกับ Jet Honda App (v1.5.0) + คอนโทรลวาดเอง
'  (การ์ด, ปุ่ม, ป้ายสถานะ, กราฟเส้น, แถบความเร็ว) — ขอบเส้นเรียบ มุมมนใหญ่ ไม่เรืองแสง
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Text
Imports System.Windows.Forms

Public Module Theme
    ' ชุดสีเดียวกับ Jet Honda App (--bg/--panel/--card/--line/--ac/--ac2 ...)
    Public ReadOnly Outer As Color = Color.FromArgb(5, 10, 20)          ' พื้นหน้าต่างด้านนอกกรอบ (#050a14)
    Public ReadOnly Bg As Color = Color.FromArgb(10, 20, 38)            ' พื้นในกรอบหลัก/หน้าต่างๆ (#0a1426)
    Public ReadOnly PanelC As Color = Color.FromArgb(12, 26, 51)        ' พื้นการ์ด (#0c1a33)
    Public ReadOnly Panel2C As Color = Color.FromArgb(15, 31, 59)       ' พื้นปุ่ม (#0f1f3b)
    Public ReadOnly LineC As Color = Color.FromArgb(28, 51, 88)         ' เส้นขอบ (#1c3358)
    Public ReadOnly InputBg As Color = Color.FromArgb(8, 18, 38)        ' พื้นช่องกรอก (#081226)
    Public ReadOnly ItemBg As Color = Color.FromArgb(9, 22, 48)         ' พื้นรายการไฟล์ (#091630)
    Public Accent As Color = Color.FromArgb(47, 124, 246)               ' สีหลัก (#2f7cf6)
    Public Accent2 As Color = Color.FromArgb(140, 200, 255)             ' สีรอง (#8cc8ff)
    Public ReadOnly TextC As Color = Color.FromArgb(233, 241, 255)
    Public ReadOnly DimC As Color = Color.FromArgb(125, 147, 184)
    Public ReadOnly Good As Color = Color.FromArgb(47, 209, 139)
    Public ReadOnly Warn As Color = Color.FromArgb(255, 176, 32)
    Public ReadOnly Bad As Color = Color.FromArgb(255, 77, 94)

    ' ชุดธีมสี: ชื่อ, สีหลัก, สีรอง
    Public ReadOnly Palettes As Object()() = {
        New Object() {"น้ำเงิน", Color.FromArgb(47, 124, 246), Color.FromArgb(140, 200, 255)},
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

    ' สีพื้นที่ปุ่ม/ป้ายควรล้างด้วย = สีพื้นของคอนโทรลแม่ (การ์ด/กรอบหลัก/แถบหัว สีไม่เหมือนกัน)
    Public Function Under(c As Control) As Color
        If c.Parent IsNot Nothing Then Return c.Parent.BackColor
        Return c.BackColor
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

    ' วาดกรอบเส้นเรียบ 1.5px แบบแอป (v1.5.0: ไม่เรืองแสงแล้ว — ชื่อฟังก์ชันคงเดิมเพื่อไม่ต้องแก้ทุกที่)
    Public Sub DrawGlowBorder(g As Graphics, r As RectangleF, radius As Single, c As Color)
        Using pen As New Pen(c, 1.5F)
            Using path = RoundRect(r, radius)
                g.DrawPath(pen, path)
            End Using
        End Using
    End Sub

    ' แสงฟุ้งนุ่มๆ รอบกรอบที่เลือกอยู่ (แท็บเมนูที่เลือก)
    Public Sub DrawSoftGlow(g As Graphics, r As RectangleF, radius As Single, c As Color)
        For i = 3 To 1 Step -1
            Using pen As New Pen(Color.FromArgb(14 * (4 - i), c), i * 3.0F)
                Using path = RoundRect(r, radius)
                    g.DrawPath(pen, path)
                End Using
            End Using
        Next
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
    Public Property Border As Color = Color.Empty          ' Empty = ขอบเส้นปกติ (ใส่สี = ขอบ/ชื่อโทนสีนั้น)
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
        Dim r As New RectangleF(4, 4, Width - 9, Height - 9)
        If r.Width < 20 OrElse r.Height < 20 Then Return
        Dim bc = If(Alarm, Theme.Bad, If(Border.IsEmpty, Theme.LineC, Theme.Mix(Theme.LineC, Border, 0.7)))
        Using b As New SolidBrush(Theme.PanelC)
            Using p = Theme.RoundRect(r, 20)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 20, bc)

        Dim hasBar = BarPercent >= 0
        Dim hasMM = (MinText <> "" OrElse MaxText <> "")
        Dim titleCol = If(Border.IsEmpty, Color.FromArgb(169, 189, 223), Theme.Mix(Color.FromArgb(169, 189, 223), Border, 0.5))
        Using f = Theme.UiFont(11), b As New SolidBrush(titleCol)
            g.DrawString(Title, f, b, r.X + 20, r.Y + 12)
        End Using

        Dim top As Single = r.Y + 36
        Dim bottom As Single = r.Bottom - If(hasBar AndAlso hasMM, 58, If(hasBar OrElse hasMM, 36, 12))
        Dim availH As Single = Math.Max(10.0F, bottom - top)
        Dim vs As Single = Math.Max(12.0F, Math.Min(availH * 0.5F, r.Width * 0.16F))
        Dim vc = If(Alarm, Theme.Bad, ValueColor)
        Using f = Theme.NumFont(vs), b As New SolidBrush(vc), fu = Theme.UiFont(Math.Max(9.0F, vs * 0.34F)), bu As New SolidBrush(Color.FromArgb(159, 181, 218))
            Dim fmt = StringFormat.GenericTypographic
            Dim sz = g.MeasureString(ValueText, f, 10000, fmt)
            Dim cy As Single = top + (availH - sz.Height) / 2
            g.DrawString(ValueText, f, b, r.X + 20, cy, fmt)
            If Unit <> "" Then
                g.DrawString(Unit, fu, bu, r.X + 20 + sz.Width + 6, cy + sz.Height * 0.78F - fu.GetHeight(g), fmt)
            End If
        End Using

        If hasBar Then
            Dim by As Single = r.Bottom - If(hasMM, 46, 24)
            Dim tw As Single = r.Width - 40
            Using b As New SolidBrush(Color.FromArgb(20, 40, 74))
                Using p = Theme.RoundRect(New RectangleF(r.X + 20, by, tw, 8), 4)
                    g.FillPath(b, p)
                End Using
            End Using
            Dim fw As Single = CSng(Math.Max(0.0, Math.Min(1.0, BarPercent))) * tw
            If fw >= 8 Then
                Dim fr As New RectangleF(r.X + 20, by, fw, 8)
                Dim plain = (ValueColor = Theme.TextC)
                Dim c1 = If(Alarm, Theme.Bad, If(plain, Theme.Accent, ValueColor))
                Dim c2 = If(Alarm, Theme.Bad, If(plain, Theme.Accent2, ValueColor))
                Using b As New LinearGradientBrush(fr, c1, c2, 0.0F)
                    Using p = Theme.RoundRect(fr, 4)
                        g.FillPath(b, p)
                    End Using
                End Using
            End If
        End If
        If hasMM Then
            Using f = Theme.UiFont(10.5F), bmin As New SolidBrush(Theme.Accent2), bmax As New SolidBrush(Theme.Bad)
                g.DrawString("▼ " & MinText, f, bmin, r.X + 18, r.Bottom - 30)
                Dim s = "▲ " & MaxText
                g.DrawString(s, f, bmax, r.Right - g.MeasureString(s, f).Width - 16, r.Bottom - 30)
            End Using
        End If
    End Sub
End Class

' -------------------------------------------------------------------- ปุ่ม
Public Class NeonButton
    Inherits DbControl

    Public Property Selected As Boolean = False
    Public Property Primary As Boolean = False        ' ปุ่มหลัก (ไล่สีน้ำเงินแบบแอป)
    Public Property Glow As Color = Color.Empty       ' Empty = สีธีม · ใส่สี = ปุ่มโทนสีนั้น (เขียว/แดง)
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
        g.Clear(Theme.Under(Me))
        Dim hasGlow = Not Glow.IsEmpty
        Dim gc = If(hasGlow, Glow, Theme.Accent)
        Dim r As New RectangleF(2, 2, Width - 5, Height - 5)
        If r.Width < 8 OrElse r.Height < 8 Then Return
        Dim rad As Single = Math.Min(16.0F, r.Height / 2)
        Dim fill As Color, border As Color, txt As Color = ForeColor
        If Primary Then
            fill = Color.FromArgb(29, 79, 176) : border = gc : txt = Color.White
        ElseIf Selected Then
            fill = If(hasGlow, Theme.Mix(Theme.Panel2C, gc, 0.3), Color.FromArgb(18, 48, 96)) : border = gc : txt = Color.White
        ElseIf hasGlow Then
            fill = Theme.Mix(Theme.Panel2C, gc, If(hover, 0.26, 0.15))
            border = Theme.Mix(Theme.LineC, gc, If(hover, 0.95, 0.55))
        Else
            fill = Theme.Panel2C
            border = If(hover, Theme.Accent, Theme.LineC)
        End If
        If Not Enabled Then
            fill = Color.FromArgb(70, fill) : border = Color.FromArgb(70, border) : txt = Theme.DimC
        End If
        Using p = Theme.RoundRect(r, rad)
            If Primary Then
                Dim a As Integer = If(Enabled, 255, 70)
                Using b As New LinearGradientBrush(r, Color.FromArgb(a, 43, 111, 224), Color.FromArgb(a, 29, 79, 176), 90.0F)
                    g.FillPath(b, p)
                End Using
            Else
                Using b As New SolidBrush(fill)
                    g.FillPath(b, p)
                End Using
            End If
            Using pen As New Pen(border, 1.5F)
                g.DrawPath(pen, p)
            End Using
        End Using
        TextRenderer.DrawText(g, Text, Font, Rectangle.Round(r), txt,
                              TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
    End Sub
End Class

' ------------------------------------------------------------- ป้ายสถานะ (ชิปแบบแอป)
Public Class StatusPill
    Inherits DbControl

    Public Property DotColor As Color = Theme.Bad

    Public Sub New()
        ForeColor = Color.FromArgb(199, 214, 239)
        Font = Theme.UiFont(9.5F, True)
        Size = New Size(118, 32)
        Margin = New Padding(0, 15, 8, 0)
    End Sub

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Under(Me))
        Dim r As New RectangleF(1, 1, Width - 3, Height - 3)
        Dim lit = (DotColor = Theme.Good OrElse DotColor = Theme.Warn OrElse DotColor = Theme.Bad)
        Dim bc = If(lit, Theme.Mix(Theme.LineC, DotColor, 0.45), Theme.LineC)
        Using pen As New Pen(bc, 1.3F)
            Using p = Theme.RoundRect(r, r.Height / 2)
                g.DrawPath(pen, p)
            End Using
        End Using
        Dim cy As Single = Height / 2.0F
        If lit Then
            Using gb As New SolidBrush(Color.FromArgb(60, DotColor))
                g.FillEllipse(gb, 9, cy - 8, 16, 16)
            End Using
        End If
        Using b As New SolidBrush(DotColor)
            g.FillEllipse(b, 13, cy - 4, 8, 8)
        End Using
        TextRenderer.DrawText(g, Text, Font, New Rectangle(28, 0, Width - 32, Height), ForeColor,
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
            Using p = Theme.RoundRect(r, 20)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 20, Theme.LineC)
        Dim plot As New RectangleF(r.X + 20, r.Y + 40, r.Width - 40, r.Height - 60)
        Using pen As New Pen(Color.FromArgb(24, 44, 78))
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
            Using p = Theme.RoundRect(r, 20)
                g.FillPath(b, p)
            End Using
        End Using
        Theme.DrawGlowBorder(g, r, 20, Theme.LineC)
        Dim txtW = 230.0F
        Dim area As New RectangleF(r.X + 22, r.Y + 16, r.Width - txtW - 40, r.Height - 50)
        Dim n = 48, gap = 4.0F
        Dim bw = (area.Width - gap * (n - 1)) / n
        Dim lit = CInt(Math.Round(Math.Min(1, Value / MaxValue) * n))
        For i = 0 To n - 1
            Using b As New SolidBrush(If(i < lit, Theme.GreenRed(i / CDbl(n - 1)), Color.FromArgb(22, 42, 76)))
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
        Using b As New SolidBrush(Color.FromArgb(20, 40, 74))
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
        TextRenderer.DrawText(g, Text, Theme.UiFont(10, True), Rectangle.Round(r), Theme.TextC,
                              TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
    End Sub
End Class
