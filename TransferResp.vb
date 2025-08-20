Public Class TransferResp
    Public origHeight As Integer
    Public origWidth As Integer

    Public Class StaffItem

        Private myStaffName As String
        Private myStaffKey As Integer

        Public Sub New(ByVal strStaffName As String)
            MyBase.New()
            Me.myStaffName = strStaffName
        End Sub

        Public ReadOnly Property ShortName() As String
            Get
                Return myStaffName
            End Get
        End Property

        Public ReadOnly Property LongName() As String
            Get
                Return myStaffName
            End Get
        End Property

        Public Overrides Function ToString() As String
            Return Me.myStaffName & " - " & Me.myStaffKey.ToString.Trim
        End Function
    End Class

    Private Sub transferresp_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        'Me.ListBox1.DataSource = StaffForm.shortstafflist
        'Me.ListBox1.DisplayMember = "staffull"
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = 0.5 * PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = 0.5 * PPSMainForm.ClientRectangle.Width
        Top = (0.25 * PPSMainForm.ClientRectangle.Height) + heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = (0.25 * PPSMainForm.ClientRectangle.Width)
        ResizeMe2(Me)

        Dim StaffMembers As New ArrayList
        Dim z As Integer
        For z = 0 To StaffForm.shortstafflist.getupperbound(0)
            Me.ListBox1.Items.Add(StaffForm.shortstafflist(z, 0))
            'StaffMembers.Add(New StaffItem(StaffForm.shortstafflist(z, 0)))
        Next

        'Try
        '    ListBox1.DataSource = StaffMembers
        '    ListBox1.DisplayMember = "mystaffname"
        '    'ListBox1.ValueMember = "mystaffname"

        'Catch ex As Exception
        '    MsgBox("Error!: " & ex.Source)
        'End Try

    End Sub

    Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
        StaffForm.whichkey = StaffForm.shortstafflist(Me.ListBox1.SelectedIndex, 1)
        StaffForm.Really = True
        Me.Close()
    End Sub

    Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
        StaffForm.Really = False
        Me.Close()
    End Sub
End Class
