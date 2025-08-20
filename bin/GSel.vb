Public Class GSel
    Private lOptionButton As Boolean = False
    Private lCustomButton As Boolean = False
    Private lInsertButton As Boolean = True
    Private lEditButton As Boolean = True
    Private lDeleteButton As Boolean = True
    Private lOkButton As Boolean = True
    Private lCancelButton As Boolean = True

    Public Property HasInsert() As Boolean
        Get
            Return lInsertButton
        End Get
        Set(ByVal value As Boolean)
            lInsertButton = value
        End Set
    End Property

    Public Property HasEdit() As Boolean
        Get
            Return lEditButton
        End Get
        Set(ByVal value As Boolean)
            lEditButton = value
        End Set
    End Property

    Public Property HasDelete() As Boolean
        Get
            Return lDeleteButton
        End Get
        Set(ByVal value As Boolean)
            lDeleteButton = value
        End Set
    End Property

    Public Property HasOk() As Boolean
        Get
            Return lOkButton
        End Get
        Set(ByVal value As Boolean)
            lOkButton = value
        End Set
    End Property

    Public Property HasCancel() As Boolean
        Get
            Return lCancelButton
        End Get
        Set(ByVal value As Boolean)
            lCancelButton = value
        End Set
    End Property

    Public Property HasOptions() As Boolean
        Get
            Return lOptionButton
        End Get
        Set(ByVal value As Boolean)
            lOptionButton = value
        End Set
    End Property

    Public Property HasCustom() As Boolean
        Get
            Return lCustomButton
        End Get
        Set(ByVal value As Boolean)
            lCustomButton = value
        End Set
    End Property

    Private Sub GSel_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

    End Sub
End Class
