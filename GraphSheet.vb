Imports System.Drawing
Imports System.ComponentModel
'<ToolboxItem(GetType(GraphSheet))> _
Public Class GraphSheet
    Inherits System.Windows.Forms.UserControl
    'Inherits System.Windows.Forms.Control

#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call

    End Sub

    'UserControl1 overrides dispose to clean up the component list.
    Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing Then
            If Not (components Is Nothing) Then
                components.Dispose()
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    Friend WithEvents lblDesc As System.Windows.Forms.Label
    Friend WithEvents pictureMain As System.Windows.Forms.PictureBox
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.lblDesc = New System.Windows.Forms.Label()
        Me.pictureMain = New System.Windows.Forms.PictureBox()
        Me.SuspendLayout()
        '
        'lblDesc
        '
        Me.lblDesc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.lblDesc.Location = New System.Drawing.Point(8, 104)
        Me.lblDesc.Name = "lblDesc"
        Me.lblDesc.TabIndex = 1
        Me.lblDesc.Visible = False
        '
        'pictureMain
        '
        Me.pictureMain.Location = New System.Drawing.Point(8, 8)
        Me.pictureMain.Name = "pictureMain"
        Me.pictureMain.TabIndex = 2
        Me.pictureMain.TabStop = False
        Me.pictureMain.Visible = False
        '
        'GraphSheet
        '
        Me.Controls.AddRange(New System.Windows.Forms.Control() {Me.pictureMain, Me.lblDesc})
        Me.Name = "GraphSheet"
        Me.Size = New System.Drawing.Size(176, 144)
        Me.ResumeLayout(False)

    End Sub

#End Region

    'graph -units holders
    Public Xscale_units As Int32 = 1
    Public Yscale_units As Int32 = 1 'step units on the axes
    Public Xscale_Max As Long = 3
    Public Yscale_Max As Long = 3

    'graph -flag for scale units description
    Public displayUnits As Boolean = False

    'graph -points holders
    Private Points() As PointF
    Private bInitializedSheet As Boolean = False

    'graph -design properties
    Public showGridLines As Boolean = True
    Public showBorder As Boolean = True

    Private oG As Graphics
    Private oGraph As Bitmap

    Private oPen As Pen
    Private oFont As Font
    Private oSolidBrush As SolidBrush

    Public fontSize As Single = 8
    Public MarginX As Int32 = 0, MarginY As Int32 = 0
    Private XPoints, YPoints As Int16
    Private Xaxis_scale, Yaxis_scale As Decimal 'the internal scale

    Public Enum PlotType
        LineGraph = 0
        Curve = 1
    End Enum

    Public Sub AddPoint(ByVal x As Decimal, ByVal y As Decimal)
        If Not bInitializedSheet Then
            initializeGraphSheet()
        End If

        If IsNothing(Points) Then
            ReDim Points(0)
        Else
            ReDim Preserve Points(UBound(Points) + 1)
        End If
        Points(UBound(Points)).X = ((x / Xscale_units) * Xaxis_scale) + MarginX
        Points(UBound(Points)).Y = (((Yscale_Max - y) / Yscale_units) * Yaxis_scale)
    End Sub

    Public Sub clearPointsTable()
        ReDim Points(0)
    End Sub

    Public Function DrawPoint(ByVal x As Decimal, ByVal y As Decimal, _
            ByVal color As Color, Optional ByVal pointSize As Single = 6) As Boolean
        Try
            If Not bInitializedSheet Then
                initializeGraphSheet()
            End If

            Dim internalX, internalY As Single
            'calculate actual point values
            internalX = ((x / Xscale_units) * Xaxis_scale) + MarginX
            internalY = (((Yscale_Max - y) / Yscale_units) * Yaxis_scale)

            'center point on sheet
            internalX -= pointSize / 2
            internalY -= pointSize / 2

            oG.FillEllipse(New SolidBrush(color), internalX, internalY, pointSize, pointSize)
            MyBase.Invalidate()
        Catch e As Exception
            Return False
        End Try

        Return True
    End Function

    Public Function DrawGraph(ByVal PlotType As PlotType, ByVal color As Color, Optional ByVal bMarkPoints As Boolean = True) As Boolean
        Try
            If Not bInitializedSheet Then
                initializeGraphSheet()
            End If

            If PlotType = PlotType.Curve Then
                oG.DrawCurve(New Pen(color), Points)
            Else
                oG.DrawLines(New Pen(color), Points)
            End If

            If bMarkPoints Then
                Dim item As PointF
                Dim internalX, internalY As Single
                For Each item In Points

                    'calculate actual point values
                    internalX = item.X
                    internalY = item.Y

                    'center point on sheet
                    internalX -= 2
                    internalY -= 2

                    oG.FillEllipse(New SolidBrush(color), internalX, internalY, 4, 4)
                Next
            End If

            MyBase.Invalidate()
        Catch e As Exception
            Return False
        End Try

        Return True
    End Function

    Public Function initializeGraphSheet() As Boolean

        Dim iTemp As Int32

        Try
            'initialize graphics 
            oGraph = New Bitmap(MyBase.Width, MyBase.Height, Drawing.Imaging.PixelFormat.Format32bppArgb)
            oG = Graphics.FromImage(oGraph)

            'initialize pen and brush and surface, for drawing
            oPen = New Pen(Color.Black)
            oFont = New Font("Verdana", 7, FontStyle.Regular)
            oSolidBrush = New SolidBrush(Color.Black)

            'load picturemain to full-size of control
            pictureMain.Left = 0
            pictureMain.Top = 0
            pictureMain.Width = MyBase.Width
            pictureMain.Height = MyBase.Height

            'initialize scale units
            XPoints = (Xscale_Max / Xscale_units)
            YPoints = (Yscale_Max / Yscale_units)
            'min values are assumed to be zero

            Xaxis_scale = (pictureMain.Width - MarginX) / XPoints
            Yaxis_scale = (pictureMain.Height - MarginY) / YPoints

            'oG.DrawString("testing", New Font("arial", 10), New SolidBrush(Color.Red), 10, 10)
            If showBorder Then
                pictureMain.BorderStyle = BorderStyle.FixedSingle
            End If

            If showGridLines Then
                Dim tempX, tempY As Single

                'X-Lines or Vertical lines
                For iTemp = 1 To XPoints
                    oG.DrawLine(New Pen(Color.LightPink), _
                        (iTemp * Xaxis_scale) + MarginX, _
                        (pictureMain.Height - MarginY), _
                        (iTemp * Xaxis_scale) + MarginX, _
                        0)

                    'print scale
                    tempX = (iTemp * Xaxis_scale) + MarginX
                    tempY = (pictureMain.Height - MarginY) - 20
                    If displayUnits Then
                        oG.DrawString(CStr(iTemp * Xscale_units), New Font("Verdana", fontSize, FontStyle.Bold), New SolidBrush(Color.Black), tempX, tempY)
                    End If
                Next
                'Y-Lines or Horizontal lines
                For iTemp = 1 To YPoints
                    oG.DrawLine(New Pen(Color.LightPink), _
                        0 + MarginX, (iTemp * Yaxis_scale), _
                        pictureMain.Width, (iTemp * Yaxis_scale))

                    'print scale
                    tempX = 0 + MarginX + 2
                    tempY = (iTemp * Yaxis_scale)
                    If displayUnits Then
                        oG.DrawString(CStr(Yscale_Max - (iTemp * Yscale_units)), New Font("Verdana", fontSize, FontStyle.Bold), New SolidBrush(Color.Black), tempX, tempY)
                    End If
                Next
            End If

            'flush and save sheet
            oG.Flush()

            'invalidate control so that paint method will be called.
            MyBase.Invalidate()

        Catch e As Exception
            Return False
        End Try

        bInitializedSheet = True
        Return True
    End Function


    Private Sub GraphSheet_Paint(ByVal sender As Object, ByVal e As System.Windows.Forms.PaintEventArgs) Handles MyBase.Paint
        If Not IsNothing(oGraph) Then
            lblDesc.Visible = False
            pictureMain.Image = oGraph
            pictureMain.Visible = True
        Else
            'no Graph .. show control Description
            lblDesc.Left = 0
            lblDesc.Top = 0
            lblDesc.Width = MyBase.Width
            lblDesc.Height = MyBase.Height
            lblDesc.Text = "GraphSheet Control - " & vbCrLf & vbCrLf & "Not Initialized (or) No graph to display"
            lblDesc.TextAlign = ContentAlignment.MiddleCenter
            lblDesc.Visible = True

        End If
    End Sub

End Class

