Public Class gFormMW
    Inherits gFormBase
    Public texttocheck As String = ""
    Public controlbeingchecked As Control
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
    Protected WithEvents btnOK As System.Windows.Forms.Button
    Protected WithEvents btnCancel As System.Windows.Forms.Button
    Protected WithEvents btnApply As System.Windows.Forms.Button
    Protected WithEvents btnSpellChkr As System.Windows.Forms.Button
    Friend WithEvents PictureBox1 As System.Windows.Forms.PictureBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(gFormMW))
        Me.btnOK = New System.Windows.Forms.Button
        Me.btnCancel = New System.Windows.Forms.Button
        Me.btnApply = New System.Windows.Forms.Button
        Me.btnSpellChkr = New System.Windows.Forms.Button
        Me.PictureBox1 = New System.Windows.Forms.PictureBox
        Me.Label1 = New System.Windows.Forms.Label
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'HelpProvider1
        '
        Me.HelpProvider1.HelpNamespace = "Q:\dotnet\htmlhelp\PPSHelp.chm"
        '
        'btnOK
        '
        Me.btnOK.Location = New System.Drawing.Point(637, 541)
        Me.btnOK.Name = "btnOK"
        Me.btnOK.Size = New System.Drawing.Size(75, 23)
        Me.btnOK.TabIndex = 1
        Me.btnOK.Text = "OK"
        '
        'btnCancel
        '
        Me.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.btnCancel.Location = New System.Drawing.Point(712, 541)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(75, 23)
        Me.btnCancel.TabIndex = 2
        Me.btnCancel.Text = "Cancel"
        '
        'btnApply
        '
        Me.btnApply.Location = New System.Drawing.Point(562, 541)
        Me.btnApply.Name = "btnApply"
        Me.btnApply.Size = New System.Drawing.Size(75, 23)
        Me.btnApply.TabIndex = 0
        Me.btnApply.Text = "Apply"
        '
        'btnSpellChkr
        '
        Me.btnSpellChkr.Font = New System.Drawing.Font("Wingdings 2", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(2, Byte))
        Me.btnSpellChkr.Location = New System.Drawing.Point(544, 541)
        Me.btnSpellChkr.Name = "btnSpellChkr"
        Me.btnSpellChkr.Size = New System.Drawing.Size(24, 23)
        Me.btnSpellChkr.TabIndex = 3
        Me.btnSpellChkr.Text = "P"
        '
        'PictureBox1
        '
        Me.PictureBox1.Image = CType(resources.GetObject("PictureBox1.Image"), System.Drawing.Image)
        Me.PictureBox1.Location = New System.Drawing.Point(152, 8)
        Me.PictureBox1.Name = "PictureBox1"
        Me.PictureBox1.Size = New System.Drawing.Size(504, 464)
        Me.PictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.CenterImage
        Me.PictureBox1.TabIndex = 4
        Me.PictureBox1.TabStop = False
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 24.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(24, 504)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(752, 32)
        Me.Label1.TabIndex = 5
        Me.Label1.Text = "This area has not yet been implimented."
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        '
        'gFormMW
        '
        Me.AcceptButton = Me.btnCancel
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.CancelButton = Me.btnCancel
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.PictureBox1)
        Me.Controls.Add(Me.btnSpellChkr)
        Me.Controls.Add(Me.btnApply)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.btnOK)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "gFormMW"
        Me.Opacity = 0.5
        Me.Text = "DialogFormBase"
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub

#End Region

    Private Sub btnOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnOK.Click
        OnOkClick(e)
    End Sub

    Private Sub btnCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnCancel.Click
        OnCancelClick(e)
    End Sub
    Private Sub btnApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnApply.Click
        OnApplyClick(e)
    End Sub

    Protected Overridable Sub OnOkClick(ByVal e As EventArgs)
        Me.Close()
        Me.Dispose()
        Me.Finalize()
    End Sub

    Protected Overridable Sub OnCancelClick(ByVal e As EventArgs)
        Me.Close()
        Me.Dispose()
        Me.Finalize()
    End Sub
    Protected Overridable Sub OnApplyClick(ByVal e As EventArgs)
    End Sub


    Private Sub btnSpellChkr_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnSpellChkr.Click
        OnSpellChkrClick(e)
    End Sub
    Protected Overridable Sub OnSpellChkrClick(ByVal e As EventArgs)
        Dim retmac As String = ""
        Dim rv As String = ""
        If "" <> texttocheck Then
            rv = texttocheck
            Dim SpellCheckThis As String = rv.Trim
            Dim lastchar As Char = SpellCheckThis.Substring(SpellCheckThis.Length - 1, 1) 'Right(thisform.spellcheckthis, 1)
            Dim tv As String = SpellCheck(SpellCheckThis)
            If Not "" = tv.Trim Then
                If SpellCheckThis.Trim = tv.Trim Then
                    MsgBox("Spell Check Completed", MsgBoxStyle.Information + MsgBoxStyle.OKOnly)
                Else
                    retmac = texttocheck
                    If tv.Substring(tv.Length - 1, 1) = Chr(13) And lastchar <> Chr(13) Then
                        tv = tv.Substring(0, tv.Length - 1)
                    End If
                    retmac = tv.Trim
                End If
            End If
            'Dim backmac As Control
            'backmac.Name = texttocheck.Substring(1, texttocheck.Length - 5)
            'oref=backmac
            'If "O" = VarType(oref) Then
            Try
                If retmac <> "" Then
                    controlbeingchecked.Text = retmac
                End If
                controlbeingchecked.Focus() 'oref.setfocus()
            Catch ex As Exception

            End Try
            'End If
            'oref = ""
        End If

    End Sub
    Private Function SpellCheck(ByRef checkme As String) As String
        Dim wdDialogToolsSpellingAndGrammar As Integer = 828
        Dim oWordSpellCheck As Object
        Dim rc As Integer = 0
        Dim tx As String = ""
        Try
            oWordSpellCheck = CreateObject("Word.Application")
            With oWordSpellCheck
                .visible = True
                .Documents.add()
                .Selection.TypeText(checkme)
                'holdstate = _Screen.WindowState
                '_Screen.WindowState = 1
                rc = .Dialogs(wdDialogToolsSpellingAndGrammar).Show
                tx = .activedocument.content.text
                '_Screen.WindowState = holdstate
                .ActiveDocument.Close(0)
                .Quit()
            End With
        Catch ex As Exception
            MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message.Trim + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine", MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly, "Error Initializing MS Word")
        End Try
        '_SCREEN.autologoff.enabled=.t.
        Return tx

    End Function

    Private Sub gFormMW_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

    End Sub
End Class