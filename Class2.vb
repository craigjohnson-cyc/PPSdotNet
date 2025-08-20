Public Class Class2
    'Imports System.Drawing
    'Imports System.IO
    'Imports System.IO.IsolatedStorage
    'Imports System.Environment
    'Imports System.Collections.Specialized

    '    Public Class Settings

    '        Private m_BackgroundColor As String
    '        Private m_RecentFiles As New StringCollection
    '        Private m_LastWindowBounds As Rectangle _
    '            = New Rectangle(0, 0, 200, 200)
    '        Private m_LastWindowState As Windows.Forms.FormWindowState _
    '            = FormWindowState.Normal

    '        <Xml.Serialization.XmlIgnore()> _
    '        Public Property LastWindowBounds() As Rectangle
    '            Get
    '                Return m_LastWindowBounds
    '            End Get
    '            Set(ByVal Value As Rectangle)
    '                m_LastWindowBounds = Value
    '            End Set
    '        End Property

    '        Public Property LastWindowPos() As Point
    '            Get
    '                Return m_LastWindowBounds.Location
    '            End Get
    '            Set(ByVal Value As Point)
    '                m_LastWindowBounds.Location = Value
    '            End Set
    '        End Property

    '        Public Property LastWindowSize() As Size
    '            Get
    '                Return m_LastWindowBounds.Size
    '            End Get
    '            Set(ByVal Value As Size)
    '                m_LastWindowBounds.Size = Value
    '            End Set
    '        End Property

    '        Public Property LastWindowState() As Windows.Forms.FormWindowState
    '            Get
    '                Return m_LastWindowState
    '            End Get
    '            Set(ByVal Value As Windows.Forms.FormWindowState)
    '                m_LastWindowState = Value
    '            End Set
    '        End Property

    '        Public Property RecentFiles() As StringCollection
    '            Get
    '                If m_RecentFiles Is Nothing Then
    '                    m_RecentFiles = New StringCollection
    '                End If
    '                Return m_RecentFiles
    '            End Get
    '            Set(ByVal Value As StringCollection)
    '                If Value Is Nothing Then
    '                    m_RecentFiles = New StringCollection
    '                Else
    '                    M_RecentFiles = Value
    '                End If
    '            End Set
    '        End Property

    '        Public Property BackgroundColor() As String
    '            Get
    '                Dim colorToReturn As String

    '                If m_BackgroundColor Is Nothing OrElse _
    '                    m_BackgroundColor = String.Empty Then
    '                    colorToReturn = ColorTranslator.ToHtml( _
    '                        Color.FromKnownColor(KnownColor.Control))
    '                Else
    '                    colorToReturn = m_BackgroundColor
    '                End If
    '                Return colorToReturn
    '            End Get
    '            Set(ByVal Value As String)
    '                If Not ColorTranslator.FromHtml(Value).IsEmpty Then
    '                    m_BackgroundColor = Value
    '                Else
    '                    m_BackgroundColor = String.Empty
    '                End If

    '            End Set
    '        End Property

    '    End Class

    '    'Figure 2 Serializing and Deserializing Your Data

    '    Public Sub SaveSettings()
    '        Dim xs As New XmlSerializer(GetType(Settings))

    '        Dim sw As New IO.StreamWriter("C:\settings.xml")
    '        xs.Serialize(sw, currentSettings)
    '        sw.Close()

    '        Dim sr As New IO.StreamReader("C:\settings.xml")
    '        currentSettings = CType(xs.Deserialize(sr), Settings)
    '        sr.Close()

    '    End Sub

    '    'Figure 3 LoadSettings

    '    Dim currentSettings As Settings

    '    Public Sub LoadSettings()
    '        Try
    '            Me.currentSettings = Settings.Load()
    '            With Me.currentSettings
    '                Me.Bounds = .LastWindowBounds
    '                Me.BackColor = ColorTranslator.FromHtml(.BackgroundColor)
    '                Me.WindowState = .LastWindowState
    '            End With
    '            UpdateRecentFileMenu()
    '        Catch ex As Exception
    '            Me.currentSettings = New Settings
    '        End Try
    '    End Sub

    '    Public Sub New()
    '        MyBase.New()

    '        'This call is required by the Windows Form Designer.
    '        InitializeComponent()

    '        'Add any initialization after the InitializeComponent() call
    '        LoadSettings()

    '    End Sub

    '    'Figure 4 SaveSettings

    '    Protected Overrides Sub OnClosing(ByVal e As _
    '        System.ComponentModel.CancelEventArgs)
    '        SaveSettings()
    '    End Sub

    '    Private Sub SaveSettings()
    '        With Me.currentSettings
    '            .LastWindowBounds = Me.Bounds
    '            .BackgroundColor = ColorTranslator.ToHtml(Me.BackColor)
    '            .LastWindowState = Me.WindowState
    '            .PersistMe()
    '        End With
    '    End Sub

End Class
