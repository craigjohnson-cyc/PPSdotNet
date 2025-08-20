Imports System.Data.Odbc
Imports System.IO
'Imports PPSGlobal

Public Class Form2
    Inherits System.Windows.Forms.Form

    Public query As String
    Public strconn As String
    Public rsCli As OdbcDataAdapter
    Public dsCli As DataSet
    Public rowCli As DataRow
    Public cn As OdbcConnection

#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call

    End Sub

    'Form overrides dispose to clean up the component list.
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
    Friend WithEvents PictureBox1 As System.Windows.Forms.PictureBox
    Friend WithEvents ListBox1 As System.Windows.Forms.ListBox
    Friend WithEvents Button1 As System.Windows.Forms.Button
    Friend WithEvents Button2 As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.PictureBox1 = New System.Windows.Forms.PictureBox
        Me.ListBox1 = New System.Windows.Forms.ListBox
        Me.Button1 = New System.Windows.Forms.Button
        Me.Button2 = New System.Windows.Forms.Button
        Me.SuspendLayout()
        '
        'PictureBox1
        '
        Me.PictureBox1.Location = New System.Drawing.Point(8, 8)
        Me.PictureBox1.Name = "PictureBox1"
        Me.PictureBox1.Size = New System.Drawing.Size(264, 264)
        Me.PictureBox1.TabIndex = 0
        Me.PictureBox1.TabStop = False
        '
        'ListBox1
        '
        Me.ListBox1.Location = New System.Drawing.Point(296, 16)
        Me.ListBox1.Name = "ListBox1"
        Me.ListBox1.Size = New System.Drawing.Size(208, 329)
        Me.ListBox1.TabIndex = 1
        '
        'Button1
        '
        Me.Button1.Location = New System.Drawing.Point(312, 368)
        Me.Button1.Name = "Button1"
        Me.Button1.TabIndex = 2
        Me.Button1.Text = "Select"
        '
        'Button2
        '
        Me.Button2.Location = New System.Drawing.Point(400, 368)
        Me.Button2.Name = "Button2"
        Me.Button2.TabIndex = 3
        Me.Button2.Text = "Cancel"
        '
        'Form2
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(520, 398)
        Me.Controls.Add(Me.Button2)
        Me.Controls.Add(Me.Button1)
        Me.Controls.Add(Me.ListBox1)
        Me.Controls.Add(Me.PictureBox1)
        Me.Name = "Form2"
        Me.Text = "Form2"
        Me.ResumeLayout(False)

    End Sub

#End Region

    Private Sub Form2_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Me.WindowState = FormWindowState.Maximized
        rsCli = New OdbcDataAdapter
        dsCli = New DataSet
        strconn = "Driver={SQL Server};Server=HABSOFT;DATABASE=PPSDotNet;UID=sa;PWD=superhoo"
        cn = New OdbcConnection(strconn)
        query = "SELECT RTRIM(LNAME)+', '+rtrim(fname)+rtrim(' '+MNAME) AS CLIFULL, fname as CLIFNAME, CLIENT_KEY, PICTURE, PICTUREEXT, IS_CURRENT FROM CLIENTS"
        rsCli = New OdbcDataAdapter(query, cn)
        dsCli = New DataSet
        rsCli.Fill(dsCli, "Clients")
        Dim Firstpass As Integer
        Firstpass = 1
        For Each rowCli In dsCli.Tables("Clients").Rows
            If Firstpass = 1 Then
                Dim ms As New MemoryStream
                ms.Write(rowCli("PICTURE"), 0, rowCli("PICTURE").Length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                Firstpass = 0
                Me.PictureBox1.Image = imager
            End If
            Me.ListBox1.Items.Add(rowCli("CLIFULL"))
        Next
    End Sub

    Private Sub ListBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ListBox1.SelectedIndexChanged
        For Each rowCli In dsCli.Tables("Clients").Rows
            If Me.ListBox1.Items(Me.ListBox1.SelectedIndex) = rowCli("CLIFULL") Then
                Dim ms As New MemoryStream
                ms.Write(rowCli("PICTURE"), 0, rowCli("PICTURE").Length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                Me.PictureBox1.Image = imager
            End If
        Next
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        For Each rowCli In dsCli.Tables("Clients").Rows
            If Me.ListBox1.Items(Me.ListBox1.SelectedIndex) = rowCli("CLIFULL") Then
                openclikey = rowCli("CLIENT_KEY")
                openclifname = rowCli("CLIFNAME").trim
            End If
        Next
        Me.Close()
    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        Me.Close()
    End Sub
End Class
