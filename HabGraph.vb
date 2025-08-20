Imports System
Imports System.Drawing

Public Class HabGraph
    Inherits Windows.Forms.PictureBox
    Public objGraphics As Graphics
    Public bmp As Bitmap
    Public activetop, activeleft, activeheight, activewidth As Single
    Public symbolsize As Single
    Public gwidth, gheight As Int32
    Public nogrids As Boolean
    Public Structure label
        Public text As String
        Public x As Single
        Public y As Single
        Public alignment As Integer ' left center right
        Public orientation As Integer '0 = normal 90 reads up 270 reads down
        'Public Shared SolidBrush As System.Drawing.SolidBrush = New SolidBrush(Color.Black)
        Public color As System.Drawing.Color
        Public SolidBrush As System.Drawing.SolidBrush
        'Public Shared font As System.Drawing.Font = New Font("Verdana", 7, FontStyle.Regular)
        Public fontname As String
        Public fontsize As Int32
        Public fontstyle As System.Drawing.FontStyle
    End Structure

    Public Structure serie
        Public legendtext As String
        Public count As String
        Public legendx As Single
        Public legendy As Single
        Public color As System.Drawing.Color
        Public Shared SolidBrush As System.Drawing.SolidBrush = New SolidBrush(color.Black)
        Public Shared Pen As System.Drawing.Pen = New Pen(Drawing.Color.Black)
        Public symbol As Integer
        Public graphpoints As graphpoint()
    End Structure

    Public Structure graphpoint
        Public x As Single
        Public y As Single
        Public connected As Boolean
    End Structure

    Public Structure bar
        Public legendtext As String
        Public count As String
        Public x1 As Single
        Public y1 As Single
        Public x2 As Single
        Public y2 As Single
        Public color As System.Drawing.Color
        Public Pen As System.Drawing.Pen
        Public SolidBrush As System.Drawing.SolidBrush
    End Structure

    Public Structure line
        Public x1 As Single
        Public y1 As Single
        Public x2 As Single
        Public y2 As Single
        Public color As System.Drawing.Color
        Public Shared Pen As System.Drawing.Pen = New Pen(Drawing.Color.Black)
        Public Shared linestyle As Integer = 0
    End Structure

    Public labels() As label
    Public series() As serie
    Public bars() As bar
    Public lines() As line


    'Private Sub HGraph_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

    'End Sub
    Public Sub checksize()
        gwidth = Me.Width
        gheight = Me.Height
        symbolsize = gheight / 40
    End Sub

    Public Sub displaygraph()

        gwidth = Me.Width
        gheight = Me.Height
        symbolsize = gheight / 40
        bmp = New Bitmap(gwidth, gheight)
        objGraphics = Graphics.FromImage(bmp)
        objGraphics.FillRectangle(New SolidBrush(Color.White), 0, 0, gwidth, gheight)
        objGraphics.DrawLine(New Pen(New SolidBrush(Color.Black), 1), _
                            (gwidth * activeleft) / 100, _
                            (gheight * (activetop + activeheight)) / 100, _
                            (gwidth * (activeleft + activewidth)) / 100, _
                            (gheight * (activetop + activeheight)) / 100) 'for horizontal line vary width (x) and hold height (y) constant
        objGraphics.DrawLine(New Pen(New SolidBrush(Color.Blue), 1), _
                            (gwidth * activeleft) / 100, _
                            (gheight * activetop) / 100, _
                            (gwidth * (activeleft)) / 100, _
                            (gheight * (activetop + activeheight)) / 100) 'for vertical line hold width (x) constant and vary height (y)

        Dim z, zz, yy As Int32
        If Not lines Is Nothing Then

            For z = 0 To lines.GetUpperBound(0)

                objGraphics.DrawLine(New Pen(New SolidBrush(lines(z).color), 1), _
                    lines(z).x1, _
                    lines(z).y1, _
                    lines(z).x2, _
                    lines(z).y2) 'for horizontal line vary width (x) and hold height (y) constant

            Next
        End If
        If Not series Is Nothing Then

            Dim actualx, actualy, nextactualx, nextactualy As Single
            For zz = 0 To series.GetUpperBound(0)
                For yy = 0 To series(zz).graphpoints.GetUpperBound(0)
                    'x and y are in 100x100 format, convert to actual pixels
                    actualx = (activeleft * gwidth / 100) + (series(zz).graphpoints(yy).x / 100) * (activewidth * gwidth / 100)
                    actualy = (activetop * gheight / 100) + ((100 - series(zz).graphpoints(yy).y) / 100) * (activeheight * gheight / 100)
                    symbol(series(zz).symbol, series(zz).color, actualx, actualy)
                    If yy < series(zz).graphpoints.GetUpperBound(0) AndAlso series(zz).graphpoints(yy).connected AndAlso series(zz).graphpoints(yy + 1).connected Then
                        nextactualx = (activeleft * gwidth / 100) + (series(zz).graphpoints(yy + 1).x / 100) * (activewidth * gwidth / 100)
                        nextactualy = (activetop * gheight / 100) + ((100 - series(zz).graphpoints(yy + 1).y) / 100) * (activeheight * gheight / 100)
                        objGraphics.DrawLine(New Pen(New SolidBrush(series(zz).color), 2), _
                             actualx, _
                             actualy, _
                             nextactualx, _
                             nextactualy) 'for horizontal line vary width (x) and hold height (y) constant

                    End If
                Next
            Next

        End If
        If Not bars Is Nothing Then


            For zz = 0 To bars.GetUpperBound(0)
                Dim actualx1, actualy1, actualx2, actualy2 As Single
                actualx1 = (activeleft * gwidth / 100) + (bars(zz).x1 / 100) * (activewidth * gwidth / 100)
                actualy1 = (activetop * gheight / 100) + ((100 - bars(zz).y1) / 100) * (activeheight * gheight / 100)
                actualx2 = (activeleft * gwidth / 100) + (bars(zz).x2 / 100) * (activewidth * gwidth / 100)
                actualy2 = (activetop * gheight / 100) + ((100 - bars(zz).y2) / 100) * (activeheight * gheight / 100)
                objGraphics.FillRectangle(New SolidBrush(bars(zz).color), Math.Min(actualx1, actualx2), Math.Min(actualy1, actualy2), Math.Abs(actualx2 - actualx1), Math.Abs(actualy2 - actualy1))
            Next

        End If

        If Not labels Is Nothing Then
            For z = 0 To labels.GetUpperBound(0)
                Dim nufont As System.Drawing.Font = New System.Drawing.Font(labels(z).fontname, labels(z).fontsize, labels(z).fontstyle)
                Dim drawFormat As New System.Drawing.StringFormat
                drawFormat.Alignment = labels(z).alignment
                If labels(z).orientation <> 0 Then
                    objGraphics.TranslateTransform(labels(z).x, labels(z).y)
                    objGraphics.RotateTransform(labels(z).orientation)
                End If
                Dim nubrush As System.Drawing.SolidBrush = New System.Drawing.SolidBrush(labels(z).color)
                If labels(z).orientation <> 0 Then
                    objGraphics.DrawString(labels(z).text, nufont, nubrush, 0, 0, drawFormat)
                Else
                    objGraphics.DrawString(labels(z).text, nufont, nubrush, labels(z).x, labels(z).y, drawFormat)
                End If
                objGraphics.ResetTransform()
            Next
        End If
        Me.Image = bmp

    End Sub


    Private Sub symbol(ByVal number, ByVal color, ByVal x, ByVal y)
        number = number Mod 11
        If number = 0 Then
            objGraphics.FillRectangle(New SolidBrush(color), x - (symbolsize / 2), y - (symbolsize / 2), symbolsize, symbolsize)
        ElseIf number = 1 Then
            objGraphics.FillEllipse(New SolidBrush(color), x - (symbolsize / 2), y - (symbolsize / 2), symbolsize, symbolsize)
        ElseIf number = 2 Then

            Dim myPoints(3) As Point
            myPoints(0) = New Point(x, y - (symbolsize / 2))
            myPoints(1) = New Point(x - (symbolsize / 2), y + (symbolsize / 2))
            myPoints(2) = New Point(x + (symbolsize / 2), y + (symbolsize / 2))
            myPoints(3) = New Point(x, y - (symbolsize / 2))

            'draw the polygon (connect the dots between the points in the array)
            objGraphics.FillPolygon(New SolidBrush(color), myPoints)


        ElseIf number = 3 Then

            Dim myPoints(4) As Point
            myPoints(0) = New Point(x, y + (symbolsize * 0.75))
            myPoints(1) = New Point(x + (symbolsize * 0.75), y)
            myPoints(2) = New Point(x, y - (symbolsize * 0.75))
            myPoints(3) = New Point(x - (symbolsize * 0.75), y)
            myPoints(4) = New Point(x, y + (symbolsize * 0.75))

            'draw the polygon (connect the dots between the points in the array)
            objGraphics.FillPolygon(New SolidBrush(color), myPoints)
        ElseIf number = 4 Then

            Dim myPoints(3) As Point
            myPoints(0) = New Point(x, y + (symbolsize * 0.65))
            myPoints(1) = New Point(x - (symbolsize * 0.65), y - (symbolsize * 0.65))
            myPoints(2) = New Point(x + (symbolsize * 0.65), y - (symbolsize * 0.65))
            myPoints(3) = New Point(x, y + (symbolsize * 0.65))

            'draw the polygon (connect the dots between the points in the array)
            objGraphics.FillPolygon(New SolidBrush(color), myPoints)

        ElseIf number = 5 Then

            objGraphics.FillEllipse(New SolidBrush(color), x - (symbolsize / 2), y - (symbolsize / 6), symbolsize, symbolsize / 3)
            objGraphics.FillEllipse(New SolidBrush(color), x - (symbolsize / 6), y - (symbolsize / 2), symbolsize / 3, symbolsize)
        ElseIf number = 6 Then

            objGraphics.DrawRectangle(New Pen(New SolidBrush(color), 2), x - (symbolsize / 2), y - (symbolsize / 2), symbolsize, symbolsize)
        ElseIf number = 7 Then
            objGraphics.DrawEllipse(New Pen(New SolidBrush(color), 2), x - (symbolsize / 2), y - (symbolsize / 2), symbolsize, symbolsize)
        ElseIf number = 8 Then

            Dim myPoints(3) As Point
            myPoints(0) = New Point(x, y - (symbolsize / 2))
            myPoints(1) = New Point(x - (symbolsize / 2), y + (symbolsize / 2))
            myPoints(2) = New Point(x + (symbolsize / 2), y + (symbolsize / 2))
            myPoints(3) = New Point(x, y - (symbolsize / 2))

            'draw the polygon (connect the dots between the points in the array)
            objGraphics.DrawPolygon(New Pen(New SolidBrush(color), 2), myPoints)


        ElseIf number = 9 Then

            Dim myPoints(4) As Point
            myPoints(0) = New Point(x, y + (symbolsize * 0.75))
            myPoints(1) = New Point(x + (symbolsize * 0.75), y)
            myPoints(2) = New Point(x, y - (symbolsize * 0.75))
            myPoints(3) = New Point(x - (symbolsize * 0.75), y)
            myPoints(4) = New Point(x, y + (symbolsize * 0.75))

            'draw the polygon (connect the dots between the points in the array)
            objGraphics.DrawPolygon(New Pen(New SolidBrush(color), 2), myPoints)
        ElseIf number = 10 Then

            Dim myPoints(3) As Point
            myPoints(0) = New Point(x, y + (symbolsize * 0.65))
            myPoints(1) = New Point(x - (symbolsize * 0.65), y - (symbolsize * 0.65))
            myPoints(2) = New Point(x + (symbolsize * 0.65), y - (symbolsize * 0.65))
            myPoints(3) = New Point(x, y + (symbolsize * 0.65))

            'draw the polygon (connect the dots between the points in the array)
            objGraphics.DrawPolygon(New Pen(New SolidBrush(color), 2), myPoints)

        End If
    End Sub

    Public Sub New()
        nogrids = False
        activetop = 10
        activeleft = 10
        activeheight = 80
        activewidth = 80
        gwidth = Me.Width
        gheight = Me.Height
        symbolsize = gheight / 40

    End Sub
End Class
