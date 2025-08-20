
Public Class cntFindCli
    Friend WithEvents FindCliClass As PPSmain.cusBehaviorFindCli

    Public Property pPictureBox() As System.Drawing.Bitmap
        Get
            Return Me.PictureBox1.Image
        End Get
        Set(ByVal value As System.Drawing.Bitmap)
            Me.PictureBox1.Image = value
        End Set
    End Property

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorFindCli)
        FindCliClass = sender
    End Sub
 End Class