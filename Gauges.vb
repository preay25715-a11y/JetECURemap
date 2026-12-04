' ============================================================================
'  Gauges.vb  -  เกจเข็มวัดรอบ/ความเร็ว และกราฟตาราง 3D
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

' ------------------------------------------------------------ เกจรอบ + ความเร็ว
Public Class SpeedoGauge
    Inherits DbControl

    Public Property Rpm As Double
    Public Property MaxRpm As Double = 15000
    Public Property RedRpm As Double = 10000
    Public Property Speed As Double
    Public Property SubText As String = "km/h · ECU"

    Private Const StartAng As Double = 135
    Private Const Sweep As Double = 270

    Private Shared Function Pt(cx As Single, cy As Single, rad As Single, angDeg As Double) As PointF
        Dim a = angDeg * Math.PI / 180
        Return New PointF(CSng(cx + rad * Math.Cos(a)), CSng(cy + rad * Math.Sin(a)))
    End Function

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.Bg)
        Dim R As Single = Math.Min(Width, Height * 1.15F) / 2 - 24
        If R < 60 Then Return
        Dim cx As Single = Width / 2.0F
        Dim cy As Single = Height / 2.0F + R * 0.08F

        ' พื้นหลังวงกลม
        Using path As New GraphicsPath()
            path.AddEllipse(cx - R, cy - R, R * 2, R * 2)
            Using br As New PathGradientBrush(path) With {.CenterColor = Theme.Panel2C, .SurroundColors = {Theme.Bg}}
                g.FillPath(br, path)
            End Using
        End Using

        ' แถบรอบด้านนอก
        Dim n = 46
        Dim segW = Sweep / n
        Dim lit = Rpm / MaxRpm * n
        For i = 0 To n - 1
            Dim a0 = StartAng + i * segW + 0.6
            Dim t = i / CDbl(n - 1)
            Dim c As Color
            If i < lit Then
                c = Theme.GreenRed(t)
            ElseIf i * MaxRpm / n >= RedRpm Then
                c = Color.FromArgb(70, 20, 25)
            Else
                c = Color.FromArgb(38, 44, 58)
            End If
            Using pen As New Pen(c, R * 0.13F)
                g.DrawArc(pen, cx - R + R * 0.07F, cy - R + R * 0.07F, (R - R * 0.07F) * 2, (R - R * 0.07F) * 2, CSng(a0), CSng(segW - 1.2))
            End Using
        Next

        ' เส้นเรดไลน์
        Dim ri = R * 0.78F
        Dim redA = StartAng + Sweep * RedRpm / MaxRpm
        Using pen As New Pen(Theme.Bad, 3)
            g.DrawArc(pen, cx - ri, cy - ri, ri * 2, ri * 2, CSng(redA), CSng(StartAng + Sweep - redA))
        End Using
        Using pen As New Pen(Color.FromArgb(90, 110, 140), 2)
            g.DrawArc(pen, cx - ri, cy - ri, ri * 2, ri * 2, CSng(StartAng), CSng(redA - StartAng))
        End Using

        ' ขีดและตัวเลข x1000
        Dim steps = CInt(MaxRpm / 1000)
        Using f = Theme.NumFont(Math.Max(9, R * 0.075F))
            For k = 0 To steps
                Dim a = StartAng + Sweep * k / steps
                Dim isRed = k * 1000 >= RedRpm
                Using pen As New Pen(If(isRed, Theme.Bad, Theme.TextC), 2.5F)
                    g.DrawLine(pen, Pt(cx, cy, ri, a), Pt(cx, cy, ri - R * 0.06F, a))
                End Using
                Dim p = Pt(cx, cy, ri - R * 0.16F, a)
                Dim s = k.ToString()
                Dim sz = g.MeasureString(s, f)
                Using b As New SolidBrush(If(isRed, Theme.Bad, Theme.TextC))
                    g.DrawString(s, f, b, p.X - sz.Width / 2, p.Y - sz.Height / 2)
                End Using
            Next
        End Using

        ' เข็ม
        Dim na = StartAng + Sweep * Math.Min(1, Math.Max(0, Rpm / MaxRpm))
        Dim p1 = Pt(cx, cy, R * 0.42F, na), p2 = Pt(cx, cy, ri + 4, na)
        Using glow As New Pen(Color.FromArgb(70, Theme.Accent2), 9), pen As New Pen(Color.White, 3.5F)
            glow.StartCap = LineCap.Round : glow.EndCap = LineCap.Round
            pen.StartCap = LineCap.Round : pen.EndCap = LineCap.Round
            g.DrawLine(glow, p1, p2)
            g.DrawLine(pen, p1, p2)
        End Using

        ' ตัวเลขความเร็ว
        Using f = Theme.NumFont(R * 0.3F)
            Dim s = Speed.ToString("0")
            Dim sz = g.MeasureString(s, f)
            Using gb As New SolidBrush(Color.FromArgb(60, Theme.Accent)), b As New SolidBrush(Color.White)
                g.DrawString(s, f, gb, cx - sz.Width / 2 + 2, cy - sz.Height / 2 + 3)
                g.DrawString(s, f, b, cx - sz.Width / 2, cy - sz.Height / 2)
            End Using
        End Using
        Using f = Theme.UiFont(Math.Max(9, R * 0.065F), True), b As New SolidBrush(Theme.Accent2)
            Dim sz = g.MeasureString(SubText, f)
            g.DrawString(SubText, f, b, cx - sz.Width / 2, cy + R * 0.26F)
        End Using
    End Sub
End Class

' ------------------------------------------------------------ ตาราง 3D
Public Class Surface3D
    Inherits DbControl

    Public Property Data As Double(,)
    Public Property RowLabels As String() = {}
    Public Property ColLabels As String() = {}
    Public Property Title As String = ""
    Public Property LiveRow As Integer = -1
    Public Property LiveCol As Integer = -1

    Private yaw As Double = -0.75
    Private pitch As Double = 0.85
    Private zoom As Double = 1.0
    Private dragPt As Point
    Private dragging As Boolean

    Public Sub Fit()
        yaw = -0.75 : pitch = 0.85 : zoom = 1.0 : Invalidate()
    End Sub

    Protected Overrides Sub OnMouseDown(e As MouseEventArgs)
        dragging = True : dragPt = e.Location : MyBase.OnMouseDown(e)
    End Sub
    Protected Overrides Sub OnMouseUp(e As MouseEventArgs)
        dragging = False : MyBase.OnMouseUp(e)
    End Sub
    Protected Overrides Sub OnMouseMove(e As MouseEventArgs)
        If dragging Then
            yaw += (e.X - dragPt.X) * 0.01
            pitch = Math.Max(0.15, Math.Min(1.5, pitch + (e.Y - dragPt.Y) * 0.01))
            dragPt = e.Location
            Invalidate()
        End If
        MyBase.OnMouseMove(e)
    End Sub
    Protected Overrides Sub OnMouseWheel(e As MouseEventArgs)
        zoom = Math.Max(0.4, Math.Min(3, zoom * If(e.Delta > 0, 1.1, 0.9)))
        Invalidate()
        MyBase.OnMouseWheel(e)
    End Sub

    Private Function Proj(x As Double, y As Double, z As Double, cx As Single, cy As Single, sc As Double,
                          ByRef depth As Double) As PointF
        Dim x1 = x * Math.Cos(yaw) - y * Math.Sin(yaw)
        Dim y1 = x * Math.Sin(yaw) + y * Math.Cos(yaw)
        depth = y1
        Return New PointF(CSng(cx + x1 * sc), CSng(cy + (y1 * Math.Sin(pitch) - z * Math.Cos(pitch)) * sc))
    End Function

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        Dim g = e.Graphics
        Theme.Smooth(g)
        g.Clear(Theme.PanelC)
        If Data Is Nothing Then
            TextRenderer.DrawText(g, "เปิด BIN และโหลดตารางก่อน", Theme.UiFont(14), ClientRectangle, Theme.DimC,
                                  TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
            Return
        End If
        Dim rows = Data.GetLength(0), cols = Data.GetLength(1)
        If rows < 2 OrElse cols < 2 Then Return
        Dim mn = Double.MaxValue, mx = Double.MinValue
        For r = 0 To rows - 1
            For c = 0 To cols - 1
                mn = Math.Min(mn, Data(r, c)) : mx = Math.Max(mx, Data(r, c))
            Next
        Next
        If mx <= mn Then mx = mn + 1
        Dim cx As Single = Width / 2.0F, cy As Single = Height / 2.0F + 20
        Dim sc = Math.Min(Width, Height) * 0.62 * zoom
        Const zH As Double = 0.55

        Dim pts(rows - 1, cols - 1) As PointF
        Dim dep(rows - 1, cols - 1) As Double
        For r = 0 To rows - 1
            For c = 0 To cols - 1
                Dim d As Double
                pts(r, c) = Proj(c / (cols - 1.0) - 0.5, 0.5 - r / (rows - 1.0), (Data(r, c) - mn) / (mx - mn) * zH, cx, cy, sc, d)
                dep(r, c) = d
            Next
        Next

        ' เรียงสี่เหลี่ยมจากไกลไปใกล้
        Dim quads As New List(Of Tuple(Of Double, Integer, Integer))
        For r = 0 To rows - 2
            For c = 0 To cols - 2
                quads.Add(Tuple.Create((dep(r, c) + dep(r + 1, c) + dep(r, c + 1) + dep(r + 1, c + 1)), r, c))
            Next
        Next
        quads.Sort(Function(a, b) a.Item1.CompareTo(b.Item1))

        Using edge As New Pen(Color.FromArgb(90, 0, 0, 0), 1)
            For Each q In quads
                Dim r = q.Item2, c = q.Item3
                Dim v = (Data(r, c) + Data(r + 1, c) + Data(r, c + 1) + Data(r + 1, c + 1)) / 4
                Dim poly = {pts(r, c), pts(r, c + 1), pts(r + 1, c + 1), pts(r + 1, c)}
                Using b As New SolidBrush(Theme.HeatColor((v - mn) / (mx - mn)))
                    g.FillPolygon(b, poly)
                End Using
                g.DrawPolygon(edge, poly)
            Next
        End Using

        ' ป้ายแกน
        Using f = Theme.NumFont(10), bw As New SolidBrush(Theme.TextC), bt As New SolidBrush(Color.FromArgb(255, 120, 100))
            Dim d As Double
            Dim stepR = Math.Max(1, rows \ 6), stepC = Math.Max(1, cols \ 5)
            For r = 0 To rows - 1 Step stepR
                If r < RowLabels.Length Then
                    Dim p = Proj(-0.58, 0.5 - r / (rows - 1.0), 0, cx, cy, sc, d)
                    g.DrawString(RowLabels(r), f, bw, p.X - 40, p.Y - 8)
                End If
            Next
            For c = 0 To cols - 1 Step stepC
                If c < ColLabels.Length Then
                    Dim p = Proj(c / (cols - 1.0) - 0.5, -0.58, 0, cx, cy, sc, d)
                    g.DrawString(ColLabels(c), f, bt, p.X - 10, p.Y)
                End If
            Next
        End Using

        ' จุด LIVE
        If LiveRow >= 0 AndAlso LiveCol >= 0 AndAlso LiveRow < rows AndAlso LiveCol < cols Then
            Dim d As Double
            Dim v = Data(LiveRow, LiveCol)
            Dim xx = LiveCol / (cols - 1.0) - 0.5, yy = 0.5 - LiveRow / (rows - 1.0)
            Dim pTop = Proj(xx, yy, (v - mn) / (mx - mn) * zH + 0.03, cx, cy, sc, d)
            Dim pBase = Proj(xx, yy, 0, cx, cy, sc, d)
            Using pen As New Pen(Color.White, 2)
                g.DrawLine(pen, pBase, pTop)
            End Using
            Using b As New SolidBrush(Theme.Accent), pen As New Pen(Color.White, 3)
                g.FillEllipse(b, pTop.X - 9, pTop.Y - 9, 18, 18)
                g.DrawEllipse(pen, pTop.X - 9, pTop.Y - 9, 18, 18)
            End Using
            Dim s = "LIVE " & v.ToString("0.000")
            Using f = Theme.NumFont(13)
                Dim sz = g.MeasureString(s, f)
                Dim box As New RectangleF(pTop.X + 14, pTop.Y - sz.Height - 10, sz.Width + 16, sz.Height + 6)
                Using b As New SolidBrush(Theme.Accent)
                    Using p = Theme.RoundRect(box, 6)
                        g.FillPath(b, p)
                    End Using
                End Using
                g.DrawString(s, f, Brushes.White, box.X + 8, box.Y + 3)
            End Using
        End If

        ' หัวข้อ + แถบสี
        Using f = Theme.NumFont(15), b As New SolidBrush(Theme.Accent2)
            g.DrawString("Z • " & Title, f, b, 20, 16)
        End Using
        Using f = Theme.UiFont(10), b As New SolidBrush(Theme.DimC)
            g.DrawString("ลากเมาส์ = หมุน · ลูกกลิ้ง = ซูม · FIT = รีเซ็ตมุมมอง · แก้ค่าในโหมด 2D", f, b, 20, 44)
        End Using
        Dim lg As New RectangleF(Width - 330, Height - 70, 300, 14)
        Using br As New LinearGradientBrush(lg, Color.Blue, Color.Red, 0.0F)
            Dim cb As New ColorBlend(6)
            cb.Colors = {Theme.HeatColor(0), Theme.HeatColor(0.2), Theme.HeatColor(0.4), Theme.HeatColor(0.6), Theme.HeatColor(0.8), Theme.HeatColor(1)}
            cb.Positions = {0.0F, 0.2F, 0.4F, 0.6F, 0.8F, 1.0F}
            br.InterpolationColors = cb
            Using p = Theme.RoundRect(lg, 7)
                g.FillPath(br, p)
            End Using
        End Using
        Using f = Theme.NumFont(11), b As New SolidBrush(Theme.TextC)
            g.DrawString(mn.ToString("0.000"), f, b, lg.X, lg.Bottom + 6)
            Dim mid = ((mn + mx) / 2).ToString("0.000")
            g.DrawString(mid, f, b, lg.X + lg.Width / 2 - g.MeasureString(mid, f).Width / 2, lg.Bottom + 6)
            Dim smx = mx.ToString("0.000")
            g.DrawString(smx, f, b, lg.Right - g.MeasureString(smx, f).Width, lg.Bottom + 6)
        End Using
    End Sub
End Class
