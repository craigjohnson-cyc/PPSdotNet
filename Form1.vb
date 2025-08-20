Imports Microsoft.Win32
Imports System
Imports System.Reflection
Imports System.Data.OleDb
Imports System.Data.Odbc
Imports System.Net
Imports System.Net.Sockets
Imports System.IO
Imports System.IO.IsolatedStorage
'Imports nsel6.Nsel6
Imports PPSGlobal
Imports ODBCLogIn
Imports CarePlans
'Imports findcli2

'<Assembly: AssemblyKeyFileAttribute("i:\dev\Habsoft.snk")> 

Namespace PPSDotNet

    Public Class Form1
        Inherits System.Windows.Forms.Form
        Public InChild As Integer = 0
        Public MyChild
        Friend WithEvents MainMenu1 As System.Windows.Forms.MainMenu
        Public MouseIsDown As Integer = 0
        Public Shared ShadowMenuArray
        Public Myself = Me
        Public origHeight As Integer = Me.Height
        Public origWidth As Integer = Me.Width
        Public Shared ControlHeights
        Public Shared ControlWidths
        Public Shared ControlTops
        Public Shared ControlLefts
        Friend WithEvents WebBrowser1 As System.Windows.Forms.WebBrowser
        Friend WithEvents WebBrowser2 As System.Windows.Forms.WebBrowser
        Friend WithEvents label10 As System.Windows.Forms.Label
        Friend WithEvents label11 As System.Windows.Forms.Label
        Friend WithEvents label12 As System.Windows.Forms.Label
        Friend WithEvents label13 As System.Windows.Forms.Label
        Friend WithEvents label14 As System.Windows.Forms.Label
        Friend WithEvents label15 As System.Windows.Forms.Label
        Friend WithEvents label16 As System.Windows.Forms.Label
        Friend WithEvents label17 As System.Windows.Forms.Label
        Friend WithEvents label20 As System.Windows.Forms.Label
        Friend WithEvents label21 As System.Windows.Forms.Label
        Friend WithEvents label22 As System.Windows.Forms.Label
        Friend WithEvents label23 As System.Windows.Forms.Label
        Friend WithEvents label24 As System.Windows.Forms.Label
        Friend WithEvents label25 As System.Windows.Forms.Label
        Friend WithEvents label26 As System.Windows.Forms.Label
        Friend WithEvents label27 As System.Windows.Forms.Label
        Public Shared ControlFontSizes

        ' Define container and behavior class for
        ' the FindCli form
        '----------------------------------------
        Friend FindCliClass As PPSmain.cusBehaviorFindCli
        Friend FindCliCtrl As PPSmain.cntFindCli

        ' define container and behavior class for
        ' the CliScres form
        '----------------------------------------
        Friend CliInfoClass As PPSmain.cusBehaviorCliScres
        Friend CliScresCtrl As PPSmain.cntCliScres

        ' Define container and behavior class for
        ' the Vision form
        '----------------------------------------
        Friend VisionClass As PPSmain.cusBehaviorVision
        Friend VisionCtrl As PPSmain.cntVision

        ' Define container and behavior class for
        ' the ToDoList form
        '----------------------------------------
        Friend ToDoListClass As PPSmain.cusBehaviorToDoList
        Friend ToDoListCtrl As PPSmain.cntToDoList

        ' Define container and behavior class for
        ' the AI (Accidents and Incidents) form
        '----------------------------------------
        Friend AIClass As PPSmain.cusBehaviorAI
        Friend AICtrl As PPSmain.cntAI

        ' Define container and behavior class for
        ' the EventLog form
        '----------------------------------------
        Friend EventLogClass As PPSmain.cusBehaviorEventLog
        Friend EventLogCtrl As PPSmain.cntEventLog

        ' Define container and behavior class for
        ' the Recommendations form
        '----------------------------------------
        Friend RecommendationsClass As PPSmain.cusBehaviorRecommendations
        Friend RecommendationsCtrl As PPSmain.cntRecommendations

        ' Define container and behavior class for
        ' the MasterPlanFolder form
        '----------------------------------------
        Friend MPFClass As PPSmain.cusBehaviorMasterPlanFolder
        Friend MPFCtrl As PPSmain.cntMasterPlanFolder

        ' Define container and behavior class for
        ' the Program Library form
        '----------------------------------------
        Friend ProgLibClass As PPSmain.cusBehaviorProgLib
        Friend ProgLibCtrl As PPSmain.cntProgLib

        ' Define container and behavior class for
        ' the Behavior Library form
        '----------------------------------------
        Friend BehaviorLibClass As PPSmain.cusBehaviorBehavLib
        Friend BehaviorLibCtrl As PPSmain.cntBehaviorLib

        ' Define container and behavior class for
        ' the Census container
        '----------------------------------------
        Friend CensusClass As PPSmain.cusBehaviorCensus
        Friend CensusCtrl As PPSmain.cntCensus

        ' Define container and behavior class for
        ' the Providers container
        '----------------------------------------
        Friend ProviderClass As PPSmain.cusBehaviorProviders
        Friend ProviderCtrl As PPSmain.cntProviders

        ' Define container and behavior class for
        ' the Staff container
        '----------------------------------------
        Friend StaffClass As PPSmain.cusBehaviorStaff
        Friend StaffCtrl As PPSmain.cntStaff

        ' Define container and behavior class for
        ' the ExportBillingP1 container
        '----------------------------------------
        Friend ExportBillingP1Class As PPSmain.cusBehaviorExportBillingP1
        Friend ExportBillingP1Ctrl As PPSmain.cntExportBillingP1

        ' Define container and behavior class for
        ' the ExportBillingP2 container
        '----------------------------------------
        Friend ExportBillingP2Class As PPSmain.cusBehaviorExportBillingP2
        Friend ExportBillingP2Ctrl As PPSmain.cntExportBillingP2

        ' Define container and behavior class for
        ' the ExportBillClients container
        '----------------------------------------
        Friend ExportBillClientsClass As PPSmain.cusBehaviorExportBillClients
        Friend ExportBillClientsCtrl As PPSmain.cntExportBillClients

        ' Define container and behavior class for
        ' the BillDefault container
        '----------------------------------------
        Friend BillDefaultsClass As PPSmain.cusBehaviorBillDefault
        Friend BillDefaultsCtrl As PPSmain.cntBillDefault

        ' Define container and behavior class for
        ' the BillGroups container
        '----------------------------------------
        Friend BillGroupsClass As PPSmain.cusBehaviorBillGroups
        Friend BillGroupsCtrl As PPSmain.cntBillGroups

        ' Define container and behavior class for
        ' the Attend container
        '----------------------------------------
        Friend AttendClass As PPSmain.cusBehaviorAttend
        Friend AttendCtrl As PPSmain.cntAttend

        ' Define container and behavior class for
        ' the PickLister container
        '----------------------------------------
        Friend PickListerClass As PPSmain.cusBehaviorPickLister
        Friend PickListerCtrl As PPSmain.cntPickLister

        ' Define container and behavior class for
        ' the GlobalSked container
        '----------------------------------------
        Friend GlobalSkedClass As PPSmain.cusBehaviorGlobalSked
        Friend GlobalSkedCtrl As PPSmain.cntGlobalSked

        ' Define container and behavior class for
        ' the TemplateScreen container
        '----------------------------------------
        Friend TemplateScreenClass As PPSmain.cusBehaviorTemplateScreen
        Friend TemplateScreenCtrl As PPSmain.cntTemplateScreen

        ' Define container and behavior class for
        ' the AgencySet container
        '----------------------------------------
        Friend AgencySetClass As PPSmain.cusBehaviorAgencySet
        Friend AgencySetCtrl As PPSmain.cntAgencySet

        ' Define container and behavior class for
        ' the ModiRepo container
        '----------------------------------------
        Friend ModiRepoClass As PPSmain.cusBehaviorModiRepo
        Friend ModiRepoCtrl As PPSmain.cntModiRepo

        ' Define container and behavior class for
        ' the UnitEval container
        '----------------------------------------
        Friend UnitEvalClass As PPSmain.cusBehaviorUnitEval
        Friend UnitEvalCtrl As PPSmain.cntUnitEval

        ' Define container and behavior class for
        ' the Secur container
        '----------------------------------------
        Friend SecurClass As PPSmain.cusBehaviorSecur
        Friend SecurCtrl As PPSmain.cntSecur

        ' Define container and behavior class for
        ' the Purgery container
        '----------------------------------------
        Friend PurgeryClass As PPSmain.cusBehaviorPurgery
        Friend PurgeryCtrl As PPSmain.cntPurgery

        ' Define container and behavior class for
        ' the SqlCommand container
        '----------------------------------------
        Friend SqlCommandClass As PPSmain.cusBehaviorSQLCommand
        Friend SqlCommandCtrl As PPSmain.cntSqlCommand

        ' Define container and behavior class for
        ' the ToExcel container
        '----------------------------------------
        Friend ToExcelClass As PPSmain.cusBehaviorToExcel
        Friend ToExcelCtrl As PPSmain.cntToExcel

        ' Define container and behavior class for
        ' the Transporter container
        '----------------------------------------
        Friend TransporterClass As PPSmain.cusBehaviorTransporter
        Friend TransporterCtrl As PPSmain.cntTransporter

        ' Define container and behavior class for
        ' the DupLearn container
        '----------------------------------------
        Friend DupLearnClass As PPSmain.cusBehaviorDupLearn
        Friend DupLearnCtrl As PPSmain.cntDupLearn

        ' Define container and behavior class for
        ' the AIGraph container
        '----------------------------------------
        Friend AIGraphClass As PPSmain.cusBehaviorAIGraph
        Friend AIGraphCtrl As PPSmain.cntAIGraph

        ' Define container and behavior class for
        ' the Fnotes container
        '----------------------------------------
        Friend FnotesClass As PPSmain.cusBehaviorFnotes
        Friend FnotesCtrl As PPSmain.cntFnotes

        ' Define container and behavior class for
        ' the CaptureAuditTrail container
        '----------------------------------------
        Friend CaptureAuditTrailClass As PPSmain.cusBehaviorCaptureAuditTrail
        Friend CaptureAuditTrailCtrl As PPSmain.cntCaptureAuditTrail

        ' Define container and behavior class for
        ' the ShowPPT container
        '----------------------------------------
        Friend ShowPPTClass As PPSmain.cusBehaviorShowPPT
        Friend ShowPPTCtrl As PPSmain.cntShowPPT

        ' Define container and behavior class for
        ' the ChangePassWord container
        '----------------------------------------
        Friend ChangePWClass As PPSmain.cusBehaviorChangePW
        Friend ChangePWCtrl As PPSmain.cntChangePassWord

        ' Define container and behavior class for
        ' the ReportScreen container
        '----------------------------------------
        Friend ReportScreenClass As PPSmain.cusBehaviorReportScreen
        Friend ReportScreenCtrl As PPSmain.cntReportScreen

        ' Define container and behavior class for
        ' the Plans container
        '----------------------------------------
        Friend PlansClass As PPSmain.cusBehaviorPlans
        Friend PlansCtrl As PPSmain.cntPlans

        ' Define container and behavior class for
        ' the Servobj container
        '----------------------------------------
        Friend ServObjClass As PPSmain.cusBehaviorServObj
        Friend ServObjCtrl As PPSmain.cntServObj

        ' Define container and behavior class for
        ' the Goals container
        '----------------------------------------
        Friend GoalsClass As PPSmain.cusBehaviorGoals
        Friend GoalsCtrl As PPSmain.cntGoals

        ' Define container and behavior class for
        ' the NursingCarePlanLib container
        '----------------------------------------
        Friend NursingCarePlanLibClass As PPSmain.cusBehaviorNursingCarePlanLib
        Friend NursingCarePlanLibCtrl As PPSmain.cntNursingCarePlanLib

        ' Define container and behavior class for
        ' the NCPcomponentLib container
        '----------------------------------------
        Friend NCPcomponentLibClass As PPSmain.cusBehaviorNCPComponentLib
        Friend NCPcomponentLibCtrl As PPSmain.cntNCPComponentLib

        ' Define container and behavior class for
        ' the TrainObj container
        '----------------------------------------
        Friend TrainObjClass As PPSmain.cusBehaviorTrainObj
        Friend TrainObjCtrl As PPSmain.cntTrainObj

        ' Define container and behavior class for
        ' the CarePlans container
        '----------------------------------------
        Friend CarePlansClass As PPSmain.cusBehaviorCarePlans
        Friend CarePlansCtrl As PPSmain.cntCarePlans

        ' Define container and behavior class for
        ' the BhvPlan container
        '----------------------------------------
        Friend BhvPlanClass As PPSmain.cusBehaviorBhvPlan
        Friend BhvPlanCtrl As PPSmain.cntBhvPlan

        ' Define container and behavior class for
        ' the Behavior container
        '----------------------------------------
        Friend BehaviorClass As PPSmain.cusBehaviorBehavior
        Friend BehaviorCtrl As PPSmain.cntBehavior

        ' Define container and behavior class for
        ' the AboutPPS container
        '----------------------------------------
        Friend AboutPPSClass As PPSmain.cusBehaviorAboutPPS
        Friend AboutPPSCtrl As PPSmain.cntAboutPPS

        ' Define container and behavior class for
        ' the AssessLib container
        '----------------------------------------
        Friend AssessLibClass As PPSmain.cusBehaviorAssessLib
        Friend AssessLibCtrl As PPSmain.cntAssessLib



#Region " Windows Form Designer generated code "

        Public Sub New()
            MyBase.New()

            'This call is required by the Windows Form Designer.
            bailpps = False
            InitializeComponent()
            If bailpps Then
                Me.Dispose()
            End If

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
        Friend WithEvents OleDbConnection1 As System.Data.OleDb.OleDbConnection
        Friend WithEvents PictureBox2 As System.Windows.Forms.PictureBox
        Friend WithEvents HelpProvider1 As System.Windows.Forms.HelpProvider
        Friend WithEvents Label1 As System.Windows.Forms.Label
        Friend WithEvents Label2 As System.Windows.Forms.Label
        Friend WithEvents Label3 As System.Windows.Forms.Label
        Friend WithEvents Label4 As System.Windows.Forms.Label
        Friend WithEvents Label5 As System.Windows.Forms.Label
        Friend WithEvents Label6 As System.Windows.Forms.Label
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
            Me.components = New System.ComponentModel.Container
            Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Form1))
            Me.MainMenu1 = New System.Windows.Forms.MainMenu(Me.components)
            Me.PictureBox1 = New System.Windows.Forms.PictureBox
            Me.OleDbConnection1 = New System.Data.OleDb.OleDbConnection
            Me.PictureBox2 = New System.Windows.Forms.PictureBox
            Me.HelpProvider1 = New System.Windows.Forms.HelpProvider
            Me.Label1 = New System.Windows.Forms.Label
            Me.Label2 = New System.Windows.Forms.Label
            Me.Label3 = New System.Windows.Forms.Label
            Me.Label4 = New System.Windows.Forms.Label
            Me.Label5 = New System.Windows.Forms.Label
            Me.Label6 = New System.Windows.Forms.Label
            Me.WebBrowser1 = New System.Windows.Forms.WebBrowser
            Me.WebBrowser2 = New System.Windows.Forms.WebBrowser
            Me.label10 = New System.Windows.Forms.Label
            Me.label11 = New System.Windows.Forms.Label
            Me.label12 = New System.Windows.Forms.Label
            Me.label13 = New System.Windows.Forms.Label
            Me.label14 = New System.Windows.Forms.Label
            Me.label15 = New System.Windows.Forms.Label
            Me.label16 = New System.Windows.Forms.Label
            Me.label17 = New System.Windows.Forms.Label
            Me.label20 = New System.Windows.Forms.Label
            Me.label21 = New System.Windows.Forms.Label
            Me.label22 = New System.Windows.Forms.Label
            Me.label23 = New System.Windows.Forms.Label
            Me.label24 = New System.Windows.Forms.Label
            Me.label25 = New System.Windows.Forms.Label
            Me.label26 = New System.Windows.Forms.Label
            Me.label27 = New System.Windows.Forms.Label
            CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).BeginInit()
            CType(Me.PictureBox2, System.ComponentModel.ISupportInitialize).BeginInit()
            Me.SuspendLayout()
            '
            'PictureBox1
            '
            Me.PictureBox1.Image = CType(resources.GetObject("PictureBox1.Image"), System.Drawing.Image)
            Me.PictureBox1.Location = New System.Drawing.Point(0, 0)
            Me.PictureBox1.Name = "PictureBox1"
            Me.PictureBox1.Size = New System.Drawing.Size(1, 1)
            Me.PictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage
            Me.PictureBox1.TabIndex = 0
            Me.PictureBox1.TabStop = False
            '
            'PictureBox2
            '
            Me.PictureBox2.Location = New System.Drawing.Point(16, 16)
            Me.PictureBox2.Name = "PictureBox2"
            Me.PictureBox2.Size = New System.Drawing.Size(295, 272)
            Me.PictureBox2.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage
            Me.PictureBox2.TabIndex = 1
            Me.PictureBox2.TabStop = False
            Me.PictureBox2.Visible = False
            '
            'HelpProvider1
            '
            Me.HelpProvider1.HelpNamespace = "C:\DotNet\PPSDotNet\PPSHelp.chm"
            '
            'Label1
            '
            Me.Label1.BackColor = System.Drawing.Color.Transparent
            Me.Label1.Font = New System.Drawing.Font("Arial", 48.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label1.ForeColor = System.Drawing.Color.MidnightBlue
            Me.Label1.Location = New System.Drawing.Point(235, 7)
            Me.Label1.Name = "Label1"
            Me.Label1.Size = New System.Drawing.Size(305, 67)
            Me.Label1.TabIndex = 4
            '
            'Label2
            '
            Me.Label2.BackColor = System.Drawing.Color.Transparent
            Me.Label2.Font = New System.Drawing.Font("Arial", 48.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label2.ForeColor = System.Drawing.Color.MidnightBlue
            Me.Label2.Location = New System.Drawing.Point(267, 74)
            Me.Label2.Name = "Label2"
            Me.Label2.Size = New System.Drawing.Size(367, 70)
            Me.Label2.TabIndex = 5
            '
            'Label3
            '
            Me.Label3.BackColor = System.Drawing.Color.Transparent
            Me.Label3.Font = New System.Drawing.Font("Arial", 48.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label3.ForeColor = System.Drawing.Color.MidnightBlue
            Me.Label3.Location = New System.Drawing.Point(299, 144)
            Me.Label3.Name = "Label3"
            Me.Label3.Size = New System.Drawing.Size(246, 70)
            Me.Label3.TabIndex = 6
            '
            'Label4
            '
            Me.Label4.BackColor = System.Drawing.Color.Transparent
            Me.Label4.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label4.ForeColor = System.Drawing.Color.White
            Me.Label4.Location = New System.Drawing.Point(16, 519)
            Me.Label4.Name = "Label4"
            Me.Label4.Size = New System.Drawing.Size(488, 24)
            Me.Label4.TabIndex = 7
            '
            'Label5
            '
            Me.Label5.BackColor = System.Drawing.Color.Transparent
            Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label5.ForeColor = System.Drawing.Color.White
            Me.Label5.Location = New System.Drawing.Point(16, 494)
            Me.Label5.Name = "Label5"
            Me.Label5.Size = New System.Drawing.Size(560, 24)
            Me.Label5.TabIndex = 8
            '
            'Label6
            '
            Me.Label6.BackColor = System.Drawing.Color.Transparent
            Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label6.ForeColor = System.Drawing.Color.Blue
            Me.Label6.Location = New System.Drawing.Point(12, 225)
            Me.Label6.Name = "Label6"
            Me.Label6.Size = New System.Drawing.Size(600, 24)
            Me.Label6.TabIndex = 9
            '
            'WebBrowser1
            '
            Me.WebBrowser1.Location = New System.Drawing.Point(332, 17)
            Me.WebBrowser1.Name = "WebBrowser1"
            Me.WebBrowser1.Size = New System.Drawing.Size(410, 529)
            Me.WebBrowser1.TabIndex = 27
            Me.WebBrowser1.Visible = False
            '
            'WebBrowser2
            '
            Me.WebBrowser2.Location = New System.Drawing.Point(16, 295)
            Me.WebBrowser2.Name = "WebBrowser2"
            Me.WebBrowser2.Size = New System.Drawing.Size(295, 251)
            Me.WebBrowser2.TabIndex = 26
            Me.WebBrowser2.Visible = False
            '
            'label10
            '
            Me.label10.BackColor = System.Drawing.Color.Transparent
            Me.label10.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label10.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label10.Location = New System.Drawing.Point(26, 257)
            Me.label10.Name = "label10"
            Me.label10.Size = New System.Drawing.Size(197, 24)
            Me.label10.TabIndex = 10
            '
            'label11
            '
            Me.label11.BackColor = System.Drawing.Color.Transparent
            Me.label11.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label11.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label11.Location = New System.Drawing.Point(26, 284)
            Me.label11.Name = "label11"
            Me.label11.Size = New System.Drawing.Size(197, 24)
            Me.label11.TabIndex = 11
            '
            'label12
            '
            Me.label12.BackColor = System.Drawing.Color.Transparent
            Me.label12.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label12.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label12.Location = New System.Drawing.Point(26, 311)
            Me.label12.Name = "label12"
            Me.label12.Size = New System.Drawing.Size(197, 24)
            Me.label12.TabIndex = 12
            '
            'label13
            '
            Me.label13.BackColor = System.Drawing.Color.Transparent
            Me.label13.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label13.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label13.Location = New System.Drawing.Point(26, 338)
            Me.label13.Name = "label13"
            Me.label13.Size = New System.Drawing.Size(197, 24)
            Me.label13.TabIndex = 13
            '
            'label14
            '
            Me.label14.BackColor = System.Drawing.Color.Transparent
            Me.label14.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label14.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label14.Location = New System.Drawing.Point(26, 365)
            Me.label14.Name = "label14"
            Me.label14.Size = New System.Drawing.Size(197, 24)
            Me.label14.TabIndex = 14
            '
            'label15
            '
            Me.label15.BackColor = System.Drawing.Color.Transparent
            Me.label15.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label15.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label15.Location = New System.Drawing.Point(26, 392)
            Me.label15.Name = "label15"
            Me.label15.Size = New System.Drawing.Size(197, 24)
            Me.label15.TabIndex = 15
            '
            'label16
            '
            Me.label16.BackColor = System.Drawing.Color.Transparent
            Me.label16.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label16.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label16.Location = New System.Drawing.Point(26, 419)
            Me.label16.Name = "label16"
            Me.label16.Size = New System.Drawing.Size(197, 24)
            Me.label16.TabIndex = 16
            '
            'label17
            '
            Me.label17.BackColor = System.Drawing.Color.Transparent
            Me.label17.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label17.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
            Me.label17.Location = New System.Drawing.Point(26, 446)
            Me.label17.Name = "label17"
            Me.label17.Size = New System.Drawing.Size(197, 24)
            Me.label17.TabIndex = 17
            '
            'label20
            '
            Me.label20.BackColor = System.Drawing.Color.Transparent
            Me.label20.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label20.ForeColor = System.Drawing.Color.Red
            Me.label20.Location = New System.Drawing.Point(241, 257)
            Me.label20.Name = "label20"
            Me.label20.Size = New System.Drawing.Size(50, 24)
            Me.label20.TabIndex = 18
            '
            'label21
            '
            Me.label21.BackColor = System.Drawing.Color.Transparent
            Me.label21.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label21.ForeColor = System.Drawing.Color.Red
            Me.label21.Location = New System.Drawing.Point(241, 284)
            Me.label21.Name = "label21"
            Me.label21.Size = New System.Drawing.Size(50, 24)
            Me.label21.TabIndex = 19
            '
            'label22
            '
            Me.label22.BackColor = System.Drawing.Color.Transparent
            Me.label22.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label22.ForeColor = System.Drawing.Color.Red
            Me.label22.Location = New System.Drawing.Point(241, 311)
            Me.label22.Name = "label22"
            Me.label22.Size = New System.Drawing.Size(50, 24)
            Me.label22.TabIndex = 20
            '
            'label23
            '
            Me.label23.BackColor = System.Drawing.Color.Transparent
            Me.label23.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label23.ForeColor = System.Drawing.Color.Red
            Me.label23.Location = New System.Drawing.Point(241, 338)
            Me.label23.Name = "label23"
            Me.label23.Size = New System.Drawing.Size(50, 24)
            Me.label23.TabIndex = 21
            '
            'label24
            '
            Me.label24.BackColor = System.Drawing.Color.Transparent
            Me.label24.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label24.ForeColor = System.Drawing.Color.Red
            Me.label24.Location = New System.Drawing.Point(241, 365)
            Me.label24.Name = "label24"
            Me.label24.Size = New System.Drawing.Size(50, 24)
            Me.label24.TabIndex = 22
            '
            'label25
            '
            Me.label25.BackColor = System.Drawing.Color.Transparent
            Me.label25.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label25.ForeColor = System.Drawing.Color.Red
            Me.label25.Location = New System.Drawing.Point(241, 392)
            Me.label25.Name = "label25"
            Me.label25.Size = New System.Drawing.Size(50, 24)
            Me.label25.TabIndex = 23
            '
            'label26
            '
            Me.label26.BackColor = System.Drawing.Color.Transparent
            Me.label26.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label26.ForeColor = System.Drawing.Color.Red
            Me.label26.Location = New System.Drawing.Point(241, 419)
            Me.label26.Name = "label26"
            Me.label26.Size = New System.Drawing.Size(50, 24)
            Me.label26.TabIndex = 24
            '
            'label27
            '
            Me.label27.BackColor = System.Drawing.Color.Transparent
            Me.label27.Font = New System.Drawing.Font("Arial", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.label27.ForeColor = System.Drawing.Color.Red
            Me.label27.Location = New System.Drawing.Point(241, 446)
            Me.label27.Name = "label27"
            Me.label27.Size = New System.Drawing.Size(50, 24)
            Me.label27.TabIndex = 25
            '
            'Form1
            '
            Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
            Me.AutoSize = True
            Me.BackgroundImage = Global.PPSmain.My.Resources.Resources.sqlrock
            Me.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch
            Me.ClientSize = New System.Drawing.Size(792, 566)
            Me.Controls.Add(Me.label27)
            Me.Controls.Add(Me.label26)
            Me.Controls.Add(Me.label25)
            Me.Controls.Add(Me.label24)
            Me.Controls.Add(Me.label23)
            Me.Controls.Add(Me.label22)
            Me.Controls.Add(Me.label21)
            Me.Controls.Add(Me.label20)
            Me.Controls.Add(Me.label17)
            Me.Controls.Add(Me.label16)
            Me.Controls.Add(Me.label15)
            Me.Controls.Add(Me.label14)
            Me.Controls.Add(Me.label13)
            Me.Controls.Add(Me.label12)
            Me.Controls.Add(Me.label11)
            Me.Controls.Add(Me.PictureBox1)
            Me.Controls.Add(Me.label10)
            Me.Controls.Add(Me.Label1)
            Me.Controls.Add(Me.Label2)
            Me.Controls.Add(Me.Label6)
            Me.Controls.Add(Me.Label5)
            Me.Controls.Add(Me.Label4)
            Me.Controls.Add(Me.Label3)
            Me.Controls.Add(Me.WebBrowser2)
            Me.Controls.Add(Me.WebBrowser1)
            Me.Controls.Add(Me.PictureBox2)
            Me.HelpButton = True
            Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
            Me.Menu = Me.MainMenu1
            Me.MinimumSize = New System.Drawing.Size(800, 600)
            Me.Name = "Form1"
            Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
            Me.Text = "The Personal Planning System"
            CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).EndInit()
            CType(Me.PictureBox2, System.ComponentModel.ISupportInitialize).EndInit()
            Me.ResumeLayout(False)

        End Sub

#End Region


        Private Sub MainMenu1_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Dim z As Integer
            ReferToCli = ""
            ReferToCliS = ""
            ReferToProv = ""
            ReferToPlan = ""
            xCaseMan = ""
            ReferToTrain = ""
            ReferToServ = ""
            ReferToGoal = ""
            ReferToObj = ""
            ReferToStep = ""
            ReferToQMRP = ""
            timeoutintervalinseconds = 0
            ReferToCP = ""
            PPSMainForm = Me
            'ReDim Preserve Form1.ControlHeights(Me.Controls.Count)
            'ReDim Preserve Form1.ControlWidths(Me.Controls.Count)
            'ReDim Preserve Form1.ControlTops(Me.Controls.Count)
            'ReDim Preserve Form1.ControlLefts(Me.Controls.Count)
            'ReDim Preserve Form1.ControlFontSizes(Me.Controls.Count)
            'For z = 0 To Me.Controls.Count - 1
            '    Form1.ControlHeights(z) = Me.Controls(z).Height
            '    Form1.ControlWidths(z) = Me.Controls(z).Width
            '    Form1.ControlTops(z) = Me.Controls(z).Top
            '    Form1.ControlLefts(z) = Me.Controls(z).Left
            '    Try
            '        Form1.ControlFontSizes(z) = Me.Controls(z).Font.Size
            '    Catch ex As Exception
            '        Form1.ControlFontSizes(z) = 0
            '    End Try
            'Next

            ''Me.IsMdiContainer = True
            'Me.Visible = False
            'Me.origHeight = Me.ClientSize.Height
            'Me.origWidth = Me.ClientSize.Width
            'Me.WindowState = FormWindowState.Maximized
            'For z = 0 To Me.Controls.Count - 1
            '    ResizeMe(Me.Controls(z), Me, z)
            'Next
            Me.Visible = True
            'ResizeMe2(Me)
            Me.Visible = False
            'widthDiff = (Me.Width - Me.ClientRectangle.Width)
            'heightDiff = (Me.Height - Me.ClientRectangle.Height)
            'borderSize = widthDiff \ 2
            'heightTitleBar = heightDiff - (2 * borderSize)
            Me.Label1.Visible = False
            Me.Label2.Visible = False
            Me.Label3.Visible = False
            Me.Label4.Visible = False
            Me.Label5.Visible = False
            Me.Label6.Visible = False
            Me.Label1.Text = "Personal"
            Me.Label2.Text = "Planning"
            Me.Label3.Text = "System"
            Me.Visible = True
            LogInProc()
            'If bailpps Then
            ' Me.Close()
            'End If
        End Sub
        Private Sub GetStats()
            With Me
                Dim notesredy As Integer = 0
                Dim tobj As Integer = 0
                Dim srvobj As Integer = 0
                Dim latenotes As Integer = 0
                Dim laterevs As Integer = 0
                Dim mynotes As Integer = 0
                Dim myrevs As Integer = 0
                Dim mytodo As Integer = 0
                Dim myobjs As Integer = 0
                Dim units As Integer = 0
                Dim daUserStats As New OdbcDataAdapter
                Dim dsUserStats As New DataSet
                Dim UserStatsCmd As New OdbcCommand
                Dim sq As String = ""
                '.label1.caption=cdow(date())+', '+cmonth(date()) + ' ' + ltrim(str(day(date()),2))+', '+str(year(date()),4)
                '.label12.caption = Trim(userfirst) + " " + Trim(userlast)
                Dim cn As New OdbcConnection(strconn)
                Try
                    cn.Open()
                    UserStatsCmd = cn.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try

                If permitted("PROGNOTE", "SELECT") Then
                    sq = "select count(*) as objcount from objectiv where resp_key=" + userstafky.ToString.Trim + " and is_service=0 and priority=1 and is_current=1"
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "objectiv")
                        If dsUserStats.Tables("objectiv").Rows.Count > 0 Then
                            Dim UserStatsRow As DataRow
                            For Each UserStatsRow In dsUserStats.Tables("objectiv").Rows
                                myobjs = UserStatsRow("objcount")
                            Next
                        End If
                        .label10.Text = "Your " + IIf("" <> Trim(refertoobj), mkplural(refertoobj), "Objectives")
                        If myobjs > 0 Then
                            .label20.Text = myobjs.ToString.Trim
                        Else
                            .label20.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from OBJECTIV table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select OBJECTIV Table")
                    End Try
                Else
                    .label10.Text = ""
                    .label20.Text = ""
                End If
                If permitted("OBJECTIV", "SELECT") And permitted("STAFF", "SELECT") Then
                    sq = "Select count(*) as objcount from objectiv where is_service=0 and priority=1 and is_current=1"
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "objectiv2")
                        If dsUserStats.Tables("objectiv2").Rows.Count > 0 Then
                            Dim UserStatsRow As DataRow
                            For Each UserStatsRow In dsUserStats.Tables("objectiv2").Rows
                                tobj = UserStatsRow("objcount")
                            Next
                        End If
                        .label11.Text = "Training " + IIf("" <> Trim(refertoobj), mkplural(refertoobj), "Objectives")
                        If tobj > 0 Then
                            .label21.Text = tobj.ToString.Trim
                        Else
                            .label21.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from OBJECTIV table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select OBJECTIV Table")
                    End Try
                Else
                    .label11.Text = ""
                    .label21.Text = ""
                End If

                If permitted("SERVOBJ", "SELECT") Then
                    sq = "Select count(*) as servobjcount from servobj where servobj.completed=' ' and (servobj.comptype=' ' or servobj.comptype='O') and servobj.plan_key=0"
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "servobj")
                        If dsUserStats.Tables("servobj").Rows.Count > 0 Then
                            Dim UserStatsRow As DataRow
                            For Each UserStatsRow In dsUserStats.Tables("servobj").Rows
                                srvobj = UserStatsRow("servobjcount")
                            Next
                        End If
                        .label12.Text = "Service " + IIf("" <> refertoobj, mkplural(refertoobj), "Objectives")
                        If srvobj > 0 Then
                            .label22.Text = srvobj.ToString.Trim
                        Else
                            .label22.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from SERVOBJ table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SERVOBJ Table")
                    End Try
                Else
                    .label12.Text = ""
                    .label22.Text = ""
                End If

                If permitted("PROGNOTE", "SELECT") And permitted("OBJECTIV", "SELECT") And permitted("SYSINFO", "SELECT") Then
                    sq = "Select sysinfo.lastdaymon,objectiv.target,objectiv.startdate,case when (select top 1 mon_ending from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) is null then '01/01/1900' else (select top 1 mon_ending from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) end as lastnoteend,objectiv.evalmon,objectiv.evalday,objectiv.resp_key from objectiv,sysinfo"
                    'sq = "Select sysinfo.lastdaymon,objectiv.target,objectiv.startdate,case when (select top 1 mon_ending from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) is null then '01/01/1900' else (select top 1 mon_ending from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) end as,objectiv.evalmon,objectiv.evalday,"
                    'sq = sq + "objectiv.resp_key from objectiv,sysinfo"
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "prognote")
                        If dsUserStats.Tables("prognote").Rows.Count > 0 Then
                            Dim InfoRay(dsUserStats.Tables("prognote").Rows.Count - 1, 6)
                            Dim infotally(0)
                            Dim UserStatsRow As DataRow
                            Dim w As Integer = 0
                            For Each UserStatsRow In dsUserStats.Tables("prognote").Rows
                                InfoRay(w, 0) = UserStatsRow("lastdaymon")
                                InfoRay(w, 1) = UserStatsRow("startdate")
                                InfoRay(w, 2) = UserStatsRow("target")
                                InfoRay(w, 3) = UserStatsRow("lastnoteend")
                                InfoRay(w, 4) = UserStatsRow("evalmon")
                                InfoRay(w, 5) = UserStatsRow("evalday")
                                InfoRay(w, 6) = UserStatsRow("resp_key")
                                w = w + 1
                            Next
                            Dim j As Integer
                            Dim LastEnd, pnd As Date
                            For j = 0 To InfoRay.GetUpperBound(0)
                                If DateAdd(DateInterval.Day, -1, InfoRay(j, 1)) > InfoRay(j, 3) Then
                                    LastEnd = DateAdd(DateInterval.Day, -1, InfoRay(j, 1))
                                Else
                                    LastEnd = InfoRay(j, 3)
                                End If
                                If LastEnd < InfoRay(j, 2) Then
                                    If InfoRay(j, 4) = 0 Then
                                        pnd = DateAdd(DateInterval.Day, InfoRay(j, 5), LastEnd)
                                    ElseIf InfoRay(j, 0) Then
                                        pnd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, LastEnd) * -1, DateAdd(DateInterval.Day, 1, LastEnd)) 'pnd=lastend+1-day(lastend)
                                        If DatePart(DateInterval.Month, LastEnd) <> DatePart(DateInterval.Month, DateAdd(DateInterval.Day, 1, LastEnd)) Then  'If Month(LastEnd) <> Month(LastEnd + 1) Then
                                            pnd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, DateAdd(DateInterval.Day, 35, pnd)) * -1, DateAdd(DateInterval.Day, 36, pnd)) 'pnd + 36 - Day(pnd + 35)
                                        End If
                                        pnd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, DateAdd(DateInterval.Day, 35, pnd)) * -1, DateAdd(DateInterval.Day, 36, pnd)) 'pnd + 36 - Day(pnd + 35)
                                        If InfoRay(j, 4) > 1 Then
                                            pnd = DateAdd(DateInterval.Month, InfoRay(j, 4) - 1, pnd) 'gomonth(pnd, InfoRay(j, 4) - 1)
                                        End If
                                    Else
                                        Dim addays As Integer
                                        addays = DatePart(DateInterval.Day, LastEnd)
                                        pnd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, LastEnd) * -1, DateAdd(DateInterval.Day, 1, LastEnd)) 'pnd = LastEnd + 1 - Day(LastEnd)
                                        pnd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, DateAdd(DateInterval.Day, 35, pnd)) * -1, DateAdd(DateInterval.Day, 36, pnd)) 'pnd = pnd + 35 - Day(pnd + 35)
                                        pnd = DateAdd(DateInterval.Day, addays, pnd)
                                        If InfoRay(j, 4) > 1 Then
                                            pnd = DateAdd(DateInterval.Month, InfoRay(j, 4) - 1, pnd) 'pnd = gomonth(pnd, InfoRay(j, 4) - 1)
                                        End If
                                    End If

                                    If pnd < Now Then 'date()
                                        ReDim Preserve infotally(j)
                                        infotally(j) = InfoRay(j, 6)
                                    End If
                                End If
                                If InfoRay(j, 6) = userstafky Then
                                    mytodo = mytodo + 1
                                Else
                                    latenotes = latenotes + 1
                                End If
                            Next
                        End If
                        .label13.Text = "Your Notes Due"
                        If mytodo > 0 Then
                            .label23.Text = mytodo.ToString.Trim
                        Else
                            .label23.Text = ""
                        End If
                        .label14.Text = "Total Notes Due"
                        If latenotes > 0 Then
                            .label24.Text = latenotes.ToString.Trim
                        Else
                            .label24.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from OBJECTIV,SYSINFO table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select OBJECTIV,SYSINFO Table")
                    End Try
                Else
                    .label13.Text = ""
                    .label14.Text = ""
                    .label23.Text = ""
                    .label24.Text = ""
                End If

                If permitted("CLIENTS", "SELECT") And permitted("PROGNOTE", "SELECT") And permitted("STAFF", "SELECT") Then
                    sq = "Select count(*) as reviewcount from clients where (clients.revduedate<=getdate() or clients.triggrdate<>' ') and clients.resp_key= " + userstafky.ToString.Trim
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "clients")
                        If dsUserStats.Tables("clients").Rows.Count > 0 Then
                            Dim UserStatsRow As DataRow
                            For Each UserStatsRow In dsUserStats.Tables("clients").Rows
                                myrevs = UserStatsRow("reviewcount")
                            Next
                        End If
                        .label15.Text = "Your Reviews Due"
                        If myrevs > 0 Then
                            .label25.Text = myrevs.ToString.Trim
                        Else
                            .label25.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from CLIENTS table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select CLIENTS Table")
                    End Try
                Else
                    .label15.Text = ""
                    .label25.Text = ""
                End If

                If permitted("CLIENTS", "SELECT") And permitted("REVIEWS", "SELECT") And permitted("STAFF", "SELECT") Then
                    sq = "select count(*) as reviewcount from clients left outer join reviews on reviews.client_key = clients.client_key where reviews.notedate<=getdate() or clients.triggrdate<>' '"
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "clients2")
                        If dsUserStats.Tables("clients2").Rows.Count > 0 Then
                            Dim UserStatsRow As DataRow
                            For Each UserStatsRow In dsUserStats.Tables("clients2").Rows
                                laterevs = UserStatsRow("reviewcount")
                            Next
                        End If
                        .label16.Text = "Total Reviews Due"
                        If laterevs > 0 Then
                            .label26.Text = laterevs.ToString.Trim
                        Else
                            .label26.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from CLIENTS table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select CLIENTS Table")
                    End Try
                Else
                    .label16.Text = ""
                    .label26.Text = ""
                End If

                If permitted("PROGNOTE", "SELECT") And permitted("CLIENTS", "SELECT") And permitted("STAFF", "SELECT") Then
                    sq = "Select count(*) as prognotecount from prognote where prognote.mon_ending<>' ' and printed=0"
                    UserStatsCmd.CommandText = sq
                    daUserStats.SelectCommand = UserStatsCmd
                    Try
                        daUserStats.Fill(dsUserStats, "prognote2")
                        If dsUserStats.Tables("prognote2").Rows.Count > 0 Then
                            Dim UserStatsRow As DataRow
                            For Each UserStatsRow In dsUserStats.Tables("prognote2").Rows
                                notesredy = UserStatsRow("prognotecount")
                            Next
                        End If
                        .label17.Text = "Notes Ready to Print"
                        If notesredy > 0 Then
                            .label27.Text = notesredy.ToString.Trim
                        Else
                            .label27.Text = ""
                        End If
                    Catch ex As Exception
                        MsgBox("Error: Unable to select from PROGNOTE table: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PROGNOTE Table")
                    End Try
                Else
                    .label17.Text = ""
                    .label27.Text = ""
                End If

                dropconn(cn)
                dsUserStats.Clear()
                dsUserStats.Dispose()
                daUserStats.Dispose()
            End With
        End Sub
        'Private Sub MaxBackground(ByVal sender As Object, ByVal Myself As Object, ByVal z As Integer)

        '    sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
        '    sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
        '    sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
        '    sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
        '    Dim YY, ZZ As Integer
        '    Dim hasfont As Integer = 0
        '    Try
        '        sender.Font.Size = Myself.ControlFontSizes(z) * (Myself.ClientSize.Width / Myself.origWidth)
        '    Catch ex As Exception
        '    End Try
        '    If sender.GetType.Name = "TabControl" Then

        '        For YY = 0 To sender.TabPages.Count - 1
        '            sender.TabPages(YY).Height = sender.TabPages(YY).Height * (Myself.ClientSize.Height / Myself.origHeight)
        '            sender.TabPages(YY).Top = sender.TabPages(YY).Top * (Myself.ClientSize.Height / Myself.origHeight)
        '            sender.TabPages(YY).Width = sender.TabPages(YY).Width * (Myself.ClientSize.Width / Myself.origWidth)
        '            sender.TabPages(YY).Left = sender.TabPages(YY).Left * (Myself.ClientSize.Width / Myself.origWidth)
        '            For ZZ = 0 To sender.TabPages(YY).Controls.Count - 1
        '                'ResizeControl(sender.TabPages(y).Controls(z))
        '                sender.TabPages(YY).Controls(ZZ).Font.Size = sender.TabPages(YY).Controls(ZZ).Font.Size * (Myself.ClientSize.Width / Myself.origWidth)
        '                sender.TabPages(YY).Controls(ZZ).Height = sender.TabPages(YY).Controls(ZZ).Height * (Myself.ClientSize.Height / Myself.origHeight)
        '                sender.TabPages(YY).Controls(ZZ).Top = sender.TabPages(YY).Controls(ZZ).Top * (Myself.ClientSize.Height / Myself.origHeight)
        '                sender.TabPages(YY).Controls(ZZ).Width = sender.TabPages(YY).Controls(ZZ).Width * (Myself.ClientSize.Width / Myself.origWidth)
        '                sender.TabPages(YY).Controls(ZZ).Left = sender.TabPages(YY).Controls(ZZ).Left * (Myself.ClientSize.Width / Myself.origWidth)
        '            Next
        '        Next
        '    End If

        '    'If sender.GetType.Name = "PictureBox" Then
        '    '    sender.Height = Myself.Height
        '    '    sender.Width = Myself.Width
        '    'End If
        'End Sub


        Private Sub RefreshMainMenu3()
            MainMenu1.MenuItems.Clear()
            Dim MenuItemText, topmenuquery, submenuquery, repeatquery, subsubmenuquery As String
            Dim strconn As String
            Dim rsTopmenu, rsSubmenu, rsRepeat, rsSubSubMenu As OdbcDataAdapter
            Dim dsrepeat As New DataSet
            Dim dssub As New DataSet
            Dim ds As New DataSet
            Dim currRow, rowTop, rowSub, rowRepeat, rowSubSub As DataRow
            Dim dex, subdex, subsubdex, ChildItemCount As Integer
            'Dim topmenuquery As String
            strconn = "Driver={SQL Server};Server=" & odbcservername & ";DATABASE=" & odbcdatabase & ";UID=" & odbcusername & ";PWD=" & loginpass
            Dim cn As New OdbcConnection(strconn)
            If openclikey > 0 Then
                topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0 AND OPENCHART=1"
            Else
                topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0 AND CLOSEDCHART=1"
            End If
            'topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0"
            rsTopmenu = New OdbcDataAdapter(topmenuquery, cn)
            Try
                rsTopmenu.Fill(ds, "PPSMenu")
            Catch ex As Exception
                MsgBox("error selecting from PPSMENU for " & topmenuquery & " : " & ex.Message & " : " & ex.Source, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select PPSMENU")
            End Try
            Dim topMenuRay(ds.Tables("PPSMenu").Rows.Count) As MenuItem
            dex = 0
            Dim subMenuRay(1) As MenuItem
            For Each rowTop In ds.Tables("PPSMenu").Rows
                If openclikey > 0 Then
                    submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT, SUBSYSTEM FROM PPSMENU WHERE OPENCHART=1 AND PARENT_KEY=" & rowTop("MENU_KEY").ToString
                Else
                    submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT, SUBSYSTEM FROM PPSMENU WHERE CLOSEDCHART=1 AND PARENT_KEY=" & rowTop("MENU_KEY").ToString
                End If
                'submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=" & rowTop("MENU_KEY").ToString
                rsSubmenu = New OdbcDataAdapter(submenuquery, cn)
                rsSubmenu.Fill(dssub, "PPSMenu2")
                ReDim subMenuRay(dssub.Tables("PPSMenu2").Rows.Count)
                ChildItemCount = dssub.Tables("PPSMenu2").Rows.Count
                If ChildItemCount > 0 Or rowTop("REPEATS") = True Then
                    MenuItemText = rowTop("MENUNAME").trim
                    If MenuItemText.Trim.EndsWith("Consumer") Then
                        MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim)
                    Else
                        If MenuItemText.Trim.StartsWith("Consumer") Then
                            MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim & "'s")
                        End If
                    End If
                    MenuItemText = MenuItemText.Replace("NCP", ReferToCP)
                    topMenuRay(dex) = New MenuItem(MenuItemText.Trim, New System.EventHandler(AddressOf GenericMenuHandler))
                    Me.MainMenu1.MenuItems.Add(topMenuRay(dex))
                    Dim parentMenuRay(1) As MenuItem
                    Dim currMenuRay(1) As MenuItem
                    Dim childMenuRay(1) As MenuItem
                    parentMenuRay = topMenuRay
                    currMenuRay = subMenuRay
                    Dim mSubSystem As String
                    Dim okToAdd As Boolean
                    For Each rowSub In dssub.Tables("PPSMenu2").Rows
                        okToAdd = False
                        mSubSystem = rowSub("SUBSYSTEM").toupper.Trim
                        If gbImplementBilling Then
                            okToAdd = True
                        ElseIf mSubSystem = "BILLING" Then
                            If Not gbImplementBilling Then
                                okToAdd = False
                            End If
                        Else
                            okToAdd = True
                        End If
                        If okToAdd Then
                            MenuItemText = rowSub("MENUNAME").trim
                            If MenuItemText.Trim.EndsWith("Consumer") Then
                                MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim)
                            Else
                                If MenuItemText.Trim.StartsWith("Consumer") Then
                                    MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim & "'s")
                                End If
                            End If
                            MenuItemText = MenuItemText.Replace("NCP", ReferToCP)
                            Try
                                currMenuRay(subdex) = New MenuItem(MenuItemText.Trim, New System.EventHandler(AddressOf GenericMenuHandler))
                            Catch ex As Exception
                                ReDim Preserve currMenuRay(currMenuRay.GetUpperBound(0) + 1)
                                currMenuRay(subdex) = New MenuItem(MenuItemText.Trim, New System.EventHandler(AddressOf GenericMenuHandler))
                            End Try
                            parentMenuRay(dex).MenuItems.Add(currMenuRay(subdex))
                            If rowSub("MENUNAME").toupper.trim = "MY TO-DO LIST" And openclikey = 0 Then
                            Else
                                BuildChildMenu(rowSub, subdex, currMenuRay, childMenuRay)
                                subdex = subdex + 1
                            End If
                            If MenuItemText.ToLower = "close folder" Then
                                subdex = currMenuRay.Length
                                ReDim currMenuRay(currMenuRay.Length + 1)
                                currMenuRay(subdex) = New MenuItem
                                currMenuRay(subdex).Text = "-"
                                parentMenuRay(dex).MenuItems.Add(currMenuRay(subdex))

                            End If
                        End If
                    Next
                End If
                rsSubmenu.Dispose()
                dssub.Clear()
                dex = dex + 1
                subdex = 0
            Next

        End Sub
        Private Sub BuildChildMenu(ByVal rowSub, ByVal dex, ByVal parentMenuRay, ByVal currMenuRay)
            Dim MenuItemText, strconn, repeatquery, submenuquery As String
            Dim rsTopmenu, rsSubmenu, rsRepeat, rsSubSubMenu As OdbcDataAdapter
            Dim dsrepeat As New DataSet
            Dim dssub As New DataSet
            Dim ds As New DataSet
            Dim rowRepeat, rowSubSub, childsub As DataRow
            Dim subdex, subsubdex, ChildItemCount, totk As Integer
            Dim subMenuRay(1) As MenuItem
            'Dim topmenuquery As String
            strconn = "Driver={SQL Server};Server=" & odbcservername & ";DATABASE=" & odbcdatabase & ";UID=" & odbcusername & ";PWD=" & loginpass
            Dim cn As New OdbcConnection(strconn)
            subdex = 0
            'Second, Add Repeats items
            If rowSub("REPEATS") = True Then
                repeatquery = rowSub("REPEATQUERY").ToString
                If repeatquery.Trim.EndsWith("CLIENT_KEY=-999") Then
                    repeatquery = repeatquery.Replace("CLIENT_KEY=-999", "CLIENT_KEY=" & openclikey.ToString.Trim)
                End If
                submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT,SUBSYSTEM FROM PPSMENU WHERE PARENT_KEY=" & rowSub("MENU_KEY").ToString
                rsRepeat = New OdbcDataAdapter(repeatquery, cn)
                rsRepeat.Fill(dsrepeat, "Repeat")
                ReDim currMenuRay(currMenuRay.Length + dsrepeat.Tables("Repeat").Rows.Count)
                If rowSub("MENUNAME").indexof("Training Objectives") >= 0 Then
                    ReDim TrainObjTitleRay(dsrepeat.Tables("Repeat").Rows.Count - 1)
                    ReDim TrainObjKeyRay(dsrepeat.Tables("Repeat").Rows.Count - 1)
                    totk = 0
                End If
                If rowSub("MENUNAME").indexof(ReferToCP) >= 0 Then
                    ReDim CarePlanTitleRay(dsrepeat.Tables("Repeat").Rows.Count - 1)
                    ReDim CarePlanKeyRay(dsrepeat.Tables("Repeat").Rows.Count - 1)
                    totk = 0
                End If
                For Each rowRepeat In dsrepeat.Tables("Repeat").Rows
                    MenuItemText = rowRepeat(0).trim
                    If MenuItemText.Trim.EndsWith("Consumer") Then
                        MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim)
                    Else
                        If MenuItemText.Trim.StartsWith("Consumer") Then
                            MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim & "'s")
                        End If
                    End If
                    MenuItemText = MenuItemText.Replace("NCP", ReferToCP)
                    ' add items to the train obj title array so they can be identified when the menu is clicked
                    If rowSub("MENUNAME").indexof("Training Objectives") >= 0 Then
                        TrainObjTitleRay(totk) = MenuItemText
                        TrainObjKeyRay(totk) = rowRepeat(3) '0
                        totk = totk + 1
                    End If
                    If rowSub("MENUNAME").tolower.indexof("behavior plan") >= 0 Then
                        BPlanTitleRay(totk) = MenuItemText
                        BPlanKeyRay(totk) = rowRepeat(3) '0
                        totk = totk + 1
                    End If
                    If rowSub("MENUNAME").indexof(ReferToCP) >= 0 Then
                        CarePlanTitleRay(totk) = MenuItemText
                        CarePlanKeyRay(totk) = rowRepeat(3) '0
                        totk = totk + 1
                    End If
                    currMenuRay(subdex) = New MenuItem(MenuItemText.Trim, New System.EventHandler(AddressOf GenericMenuHandler))
                    parentMenuRay(dex).MenuItems.Add(currMenuRay(subdex))
                    subdex = subdex + 1
                Next
                subdex = currMenuRay.length
                ReDim currMenuRay(currMenuRay.length + 1)
                currMenuRay(subdex) = New MenuItem
                currMenuRay(subdex).text = "-"
                parentMenuRay(dex).menuitems.add(currMenuRay(subdex))
                'currMenuRay(subdex - 1).seperator = True
            End If
            'First determine if there are any children for this level
            If openclikey > 0 Then
                submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT, SUBSYSTEM FROM PPSMENU WHERE OPENCHART=1 AND PARENT_KEY=" & rowSub("MENU_KEY").ToString
            Else
                submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT, SUBSYSTEM FROM PPSMENU WHERE CLOSEDCHART=1 AND PARENT_KEY=" & rowSub("MENU_KEY").ToString
            End If
            rsSubmenu = New OdbcDataAdapter(submenuquery, cn)
            rsSubmenu.Fill(dssub, "PPSMenu2")
            ChildItemCount = dssub.Tables("PPSMenu2").Rows.Count
            If ChildItemCount > 0 Then
                subdex = currMenuRay.length
                ReDim currMenuRay(dssub.Tables("PPSMenu2").Rows.Count)
                ' Add any additional menu selections to the train obj title array
                If rowSub("MENUNAME").indexof("Training Objectives") >= 0 Then
                    totk = TrainObjTitleRay.GetUpperBound(0)
                    ReDim Preserve TrainObjTitleRay(TrainObjTitleRay.GetUpperBound(0) + dssub.Tables("PPSMenu2").Rows.Count)
                    ReDim Preserve TrainObjKeyRay(TrainObjKeyRay.GetUpperBound(0) + dssub.Tables("PPSMenu2").Rows.Count)
                End If
                If rowSub("MENUNAME").tolower.indexof("behavior plan") >= 0 Then
                    totk = BPlanTitleRay.GetUpperBound(0)
                    ReDim Preserve BPlanTitleRay(BPlanTitleRay.GetUpperBound(0) + dssub.Tables("PPSMenu2").Rows.Count)
                    ReDim Preserve BPlanKeyRay(BPlanKeyRay.GetUpperBound(0) + dssub.Tables("PPSMenu2").Rows.Count)
                End If
                If rowSub("MENUNAME").indexof(ReferToCP) >= 0 Then
                    totk = CarePlanTitleRay.GetUpperBound(0)
                    ReDim Preserve CarePlanTitleRay(TrainObjTitleRay.GetUpperBound(0) + dssub.Tables("PPSMenu2").Rows.Count)
                    ReDim Preserve CarePlanKeyRay(TrainObjKeyRay.GetUpperBound(0) + dssub.Tables("PPSMenu2").Rows.Count)
                End If

                For Each childsub In dssub.Tables("PPSMenu2").Rows
                    If Not gbImplementBilling And childsub("SUBSYSTEM").toupper = "BILLING" Then
                    Else
                        MenuItemText = childsub("MENUNAME").trim
                        If MenuItemText.Trim.EndsWith("Consumer") Then
                            MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim)
                        Else
                            If MenuItemText.Trim.StartsWith("Consumer") Then
                                MenuItemText = MenuItemText.Replace("Consumer", openfirst.Trim & "'s")
                            End If
                        End If
                        MenuItemText = MenuItemText.Replace("NCP", ReferToCP)
                        ' Add any additional menu selections to the train obj title array
                        If rowSub("MENUNAME").indexof("Training Objectives") >= 0 Then
                            totk = totk + 1
                            TrainObjTitleRay(totk) = MenuItemText
                            TrainObjKeyRay(totk) = 0
                        End If
                        If rowSub("MENUNAME").indexof(ReferToCP) >= 0 Then
                            totk = totk + 1
                            CarePlanTitleRay(totk) = MenuItemText
                            CarePlanKeyRay(totk) = 0
                        End If
                        If currMenuRay.length < subdex + 1 Then
                            ReDim currMenuRay(subdex + 1)
                        End If
                        currMenuRay(subdex) = New MenuItem(MenuItemText.Trim, New System.EventHandler(AddressOf GenericMenuHandler))
                        parentMenuRay(dex).MenuItems.Add(currMenuRay(subdex))
                        subdex = subdex + 1
                        Dim childMenuRay(1) As MenuItem
                        BuildChildMenu(childsub, subdex, currMenuRay, childMenuRay)
                    End If
                Next
            End If

        End Sub
        Public Sub ClientOpened()
            'hide all main form controls
            '---------------------------
            ShowMainBackground(False)
            Me.PictureBox2.Visible = False
            Me.WebBrowser1.Visible = False
            Me.WebBrowser2.Visible = False

            'Me.Visible = False
            RefreshMainMenu3()
            If openclikey > 0 Then
                Dim MenuHigh As Integer = SystemInformation.MenuHeight
                Dim widthDiff As Integer = (Me.Width - Me.ClientRectangle.Width)
                Dim heightDiff As Integer = (Me.Height - Me.ClientRectangle.Height)
                Dim borderSize As Integer = widthDiff \ 2
                Dim heightTitleBar As Integer = heightDiff - borderSize
                drawcliwind()
                Me.PictureBox2.Visible = True
                Me.WebBrowser1.Visible = True
                Me.WebBrowser2.Visible = True
            Else
                'ShowMainBackground(True)

            End If
        End Sub
        Private Sub ClientClosed()
            openclikey = 0
            'Me.Visible = False
            RefreshMainMenu3()
            undrawcliwind()
            Me.PictureBox2.Visible = False
            Me.WebBrowser1.Visible = False
            Me.WebBrowser2.Visible = False
            GetStats()
            ShowMainBackground(True)
            Me.Label1.Visible = True
            Me.Label2.Visible = True
            Me.Label3.Visible = True
            Me.Label4.Visible = True
            Me.Label5.Text = "Using database " + odbcdatabase.Trim + " on server " + odbcservername.Trim
            Me.Label5.Visible = True
            Me.Label6.Text = "Welcome to PPS," + userfirst.Trim + " " + userlast.Trim + "!"
            Me.Label6.Visible = True
            'Me.Visible = True

        End Sub
        Private Sub ShowReports(ByVal sender As Object)
            ppsrepname = sender.Text
            Dim daPPSRepNo As New OdbcDataAdapter
            Dim dsPPSRepNo As New DataSet
            oCmd.CommandText = "SELECT PPSREP_KEY FROM PPSREPO WHERE REPONAME='" & sender.text.Trim & "'"
            daPPSRepNo.SelectCommand = oCmd
            Try
                daPPSRepNo.Fill(dsPPSRepNo, "PPSREPO")
                If dsPPSRepNo.Tables("PPSREPO").Rows.Count > 0 Then
                    ppsrepno = dsPPSRepNo.Tables("PPSREPO").Rows(0).Item(0)
                End If
            Catch ex As Exception
                MsgBox("oops")
            End Try
            'MsgBox("Need to showdialog for reportscreen")
            RptName = sender.Text

            ShowMainBackground(False)

            If ReportScreenClass Is Nothing Then
                ReportScreenClass = New cusBehaviorReportScreen
                ReportScreenCtrl = New cntReportScreen
                ReportScreenCtrl.SetReference(ReportScreenClass)

                'add the ReportScreen container to the form
                '---------------------------------------------
                Me.Controls.Add(ReportScreenCtrl)
                ReportScreenCtrl.Top = 0
                ReportScreenCtrl.Left = 0

                'perform the load logic
                '----------------------
                ReportScreenClass.ActionOnReportScreen_Load(ReportScreenCtrl, Me)
            End If

            ReportScreenCtrl.Visible = True
            Me.Visible = True

        End Sub
        Private Sub ShowFindCli()
            ShowMainBackground(False)
            'Instanciate the logic class
            '---------------------------
            If FindCliClass Is Nothing Then
                FindCliClass = New PPSmain.cusBehaviorFindCli
                FindCliCtrl = New cntFindCli
                'Add the FindCli container to the form
                '-------------------------------------
                FindCliCtrl.SetReference(FindCliClass)
                Me.Controls.Add(FindCliCtrl)
                FindCliCtrl.Top = 0
                FindCliCtrl.Left = 0
                'Perfrom Load logic
                '------------------
                FindCliClass.ActionOnLoad(FindCliCtrl, Me)

            End If

            FindCliCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowCliScres()
            ShowMainBackground(False)
            CliScresPage = "KeyInfo"
            If CliInfoClass Is Nothing Then
                CliInfoClass = New PPSmain.cusBehaviorCliScres
                CliScresCtrl = New cntCliScres
                CliScresCtrl.SetReference(CliInfoClass)
                'Add the CliScresCtrl to the form
                '--------------------------------
                Me.Controls.Add(CliScresCtrl)
                CliScresCtrl.Top = 0
                CliScresCtrl.Left = 0
                'Perform the load logic
                '----------------------
                CliInfoClass.ActionOnCliScres_Load(CliScresCtrl, Me)
            End If

            CliScresCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowVision()
            ShowMainBackground(False)
            If VisionClass Is Nothing Then
                VisionClass = New PPSmain.cusBehaviorVision
                VisionCtrl = New cntVision
                VisionCtrl.SetReference(VisionClass)
                ' add the VisionCtrl to the form
                '-------------------------------
                Me.Controls.Add(VisionCtrl)
                VisionCtrl.Top = 0
                VisionCtrl.Left = 0
                'Perform the load logic
                '----------------------
                VisionClass.ActionOnVision_Load(VisionCtrl, Me)
            End If

            VisionCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowToDoList()
            ShowMainBackground(False)
            If ToDoListClass Is Nothing Then
                ToDoListClass = New PPSmain.cusBehaviorToDoList
                ToDoListCtrl = New cntToDoList
                ToDoListCtrl.SetReference(ToDoListClass)
                ' add the VisionCtrl to the form
                '-------------------------------
                Me.Controls.Add(ToDoListCtrl)
                ToDoListCtrl.Top = 0
                ToDoListCtrl.Left = 0
                'Perform the load logic
                '----------------------
                ToDoListClass.ActionOn_ToDoList_Load(ToDoListCtrl, Me)

            End If

            ToDoListCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowAI()
            If AIClass Is Nothing Then
                AIClass = New PPSmain.cusBehaviorAI
                AICtrl = New cntAI
                AICtrl.SetReference(AIClass)
                ' add the AICtrl to the form
                '---------------------------
                Me.Controls.Add(AICtrl)
                AICtrl.Top = 0
                AICtrl.Left = 0
                ' perform the load logic
                '-----------------------
                AIClass.ActionOnAI_Load(AICtrl, Me)
            End If

            AICtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowEventLog()
            If EventLogClass Is Nothing Then
                EventLogClass = New PPSmain.cusBehaviorEventLog
                EventLogCtrl = New cntEventLog
                EventLogCtrl.SetReference(EventLogClass)
                'add the EventLogCtrl to the form
                '--------------------------------
                Me.Controls.Add(EventLogCtrl)
                EventLogCtrl.Top = 0
                EventLogCtrl.Left = 0

                'perform the load logic
                '----------------------
                EventLogClass.ActionOnEventLog_Load(EventLogCtrl, Me)
            End If

            EventLogCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowRecommendations()
            If RecommendationsClass Is Nothing Then
                RecommendationsClass = New PPSmain.cusBehaviorRecommendations
                RecommendationsCtrl = New cntRecommendations
                RecommendationsCtrl.SetReference(RecommendationsClass)
                'add the RecommendationsCtrl to the form
                '--------------------------------
                Me.Controls.Add(RecommendationsCtrl)
                RecommendationsCtrl.Top = 0
                RecommendationsCtrl.Left = 0

                'perform the load logic
                '----------------------
                RecommendationsClass.ActionOnRecommendations_Load(RecommendationsCtrl, Me)
            End If

            RecommendationsCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowMasterPlanFolder()
            ShowMainBackground(False)

            If MPFClass Is Nothing Then
                MPFClass = New PPSmain.cusBehaviorMasterPlanFolder
                MPFCtrl = New cntMasterPlanFolder
                MPFCtrl.SetReference(MPFClass)
                'add the MPFCtrl to the form
                '---------------------------
                Me.Controls.Add(MPFCtrl)
                MPFCtrl.Top = 0
                MPFCtrl.Left = 0

                'perform the load logic
                '----------------------
                MPFClass.ActionOnMasterPlanFolder_Load(MPFCtrl, Me)
            End If

            MPFCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowProgramLibrary()
            ShowMainBackground(False)

            If ProgLibClass Is Nothing Then
                ProgLibClass = New cusBehaviorProgLib
                ProgLibCtrl = New cntProgLib
                ProgLibCtrl.SetReference(ProgLibClass)

                'add the Program Library container to the form
                '---------------------------------------------
                Me.Controls.Add(ProgLibCtrl)
                ProgLibCtrl.Top = 0
                ProgLibCtrl.Left = 0

                'perform the load logic
                '----------------------
                ProgLibClass.ActionOnProgLib_Load(ProgLibCtrl, Me)
            End If

            ProgLibCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowBehaviorLibrary()
            ShowMainBackground(False)

            If BehaviorLibClass Is Nothing Then
                BehaviorLibClass = New cusBehaviorBehavLib
                BehaviorLibCtrl = New cntBehaviorLib
                BehaviorLibCtrl.SetReference(BehaviorLibClass)

                'add the Behavior Library container to the form
                '----------------------------------------------
                Me.Controls.Add(BehaviorLibCtrl)
                BehaviorLibCtrl.Top = 0
                BehaviorLibCtrl.Left = 0

                'perform the load logic
                '----------------------
                BehaviorLibClass.ActionOnBehavLib_Load(BehaviorLibCtrl, Me)
            End If

            BehaviorLibCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowCensus()
            ShowMainBackground(False)

            If CensusClass Is Nothing Then
                CensusClass = New cusBehaviorCensus
                CensusCtrl = New cntCensus
                CensusCtrl.SetReference(CensusClass)

                'Add the Census container to the form
                '------------------------------------
                Me.Controls.Add(CensusCtrl)
                CensusCtrl.Top = 0
                CensusCtrl.Left = 0

                'perform the load logic
                '----------------------
                CensusClass.ActionOnCensus_Load(CensusCtrl, Me)
            End If

            CensusCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowProviders()

            If ProviderClass Is Nothing Then
                ProviderClass = New cusBehaviorProviders
                ProviderCtrl = New cntProviders
                ProviderCtrl.SetReference(ProviderClass)

                'add the Providers container to the form
                '---------------------------------------
                Me.Controls.Add(ProviderCtrl)
                ProviderCtrl.Top = 0
                ProviderCtrl.Left = 0

                'perform the load logic
                '----------------------
                ProviderClass.ActionOnProviders_Load(ProviderCtrl, Me)
            End If

            ProviderCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowStaff()

            If StaffClass Is Nothing Then
                StaffClass = New cusBehaviorStaff
                StaffCtrl = New cntStaff
                StaffCtrl.SetReference(StaffClass)

                'add the Staff container to the form
                '-----------------------------------
                Me.Controls.Add(StaffCtrl)
                StaffCtrl.Top = 0
                StaffCtrl.Left = 0

                'perform the load logic
                '----------------------
                StaffClass.ActionOnStaff_Load(StaffCtrl, Me)
            End If

            StaffCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowBillingExportP1()

            If ExportBillingP1Class Is Nothing Then
                ExportBillingP1Class = New cusBehaviorExportBillingP1
                ExportBillingP1Ctrl = New cntExportBillingP1
                ExportBillingP1Ctrl.SetReference(ExportBillingP1Class)

                'add the ExportBillingP1 container to the form
                '---------------------------------------------
                Me.Controls.Add(ExportBillingP1Ctrl)
                ExportBillingP1Ctrl.Top = 0
                ExportBillingP1Ctrl.Left = 0

                'perform the load logic
                '----------------------
                ExportBillingP1Class.ActionOnExportBillingP1_Load(ExportBillingP1Ctrl, Me)
            End If

            ExportBillingP1Ctrl.Visible = True
            Me.Visible = True
        End Sub
        Private Sub ShowBillingExportP2()

            If ExportBillingP2Class Is Nothing Then
                ExportBillingP2Class = New cusBehaviorExportBillingP2
                ExportBillingP2Ctrl = New cntExportBillingP2
                ExportBillingP2Ctrl.SetReference(ExportBillingP2Class)

                'add the ExportBillingP2 container to the form
                '---------------------------------------------
                Me.Controls.Add(ExportBillingP2Ctrl)
                ExportBillingP2Ctrl.Top = 0
                ExportBillingP2Ctrl.Left = 0

                'perform the load logic
                '----------------------
                ExportBillingP2Class.ActionOnExportBillingP2_Load(ExportBillingP2Ctrl, Me)
            End If

            ExportBillingP2Ctrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowExportBillClients()

            If ExportBillClientsClass Is Nothing Then
                ExportBillClientsClass = New cusBehaviorExportBillClients
                ExportBillClientsCtrl = New cntExportBillClients
                ExportBillClientsCtrl.SetReference(ExportBillClientsClass)

                'add the ExportBillClients container to the form
                '---------------------------------------------
                Me.Controls.Add(ExportBillClientsCtrl)
                ExportBillClientsCtrl.Top = 0
                ExportBillClientsCtrl.Left = 0

                'perform the load logic
                '----------------------
                ExportBillClientsClass.ActionOnExportBillClients_Load(ExportBillClientsCtrl, Me)
            End If

            ExportBillClientsCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowBillDefaults()
            If BillDefaultsClass Is Nothing Then
                BillDefaultsClass = New cusBehaviorBillDefault
                BillDefaultsCtrl = New cntBillDefault
                BillDefaultsCtrl.SetReference(BillDefaultsClass)

                'add the BillDefaults container to the form
                '---------------------------------------------
                Me.Controls.Add(BillDefaultsCtrl)
                BillDefaultsCtrl.Top = 0
                BillDefaultsCtrl.Left = 0

                'perform the load logic
                '----------------------
                BillDefaultsClass.ActionOnBillDefault_Load(BillDefaultsCtrl, Me)
            End If

            BillDefaultsCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowBillGroups()
            ShowMainBackground(False)

            If BillGroupsClass Is Nothing Then
                BillGroupsClass = New cusBehaviorBillGroups
                BillGroupsCtrl = New cntBillGroups
                BillGroupsCtrl.SetReference(BillGroupsClass)

                'add the BillGroups container to the form
                '---------------------------------------------
                Me.Controls.Add(BillGroupsCtrl)
                BillGroupsCtrl.Top = 0
                BillGroupsCtrl.Left = 0

                'perform the load logic
                '----------------------
                BillGroupsClass.ActionOnBillGroups_Load(BillGroupsCtrl, Me)
            End If

            BillGroupsCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowAttendance()

            If AttendClass Is Nothing Then
                AttendClass = New cusBehaviorAttend
                AttendCtrl = New cntAttend
                AttendCtrl.SetReference(AttendClass)

                'add the Attend container to the form
                '---------------------------------------------
                Me.Controls.Add(AttendCtrl)
                AttendCtrl.Top = 0
                AttendCtrl.Left = 0

                'perform the load logic
                '----------------------
                AttendClass.ActionOnAttend_Load(AttendCtrl, Me)
            End If

            AttendCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowPickLister()
            ShowMainBackground(False)

            If PickListerClass Is Nothing Then
                PickListerClass = New cusBehaviorPickLister
                PickListerCtrl = New cntPickLister
                PickListerCtrl.SetReference(PickListerClass)

                'add the PickLister container to the form
                '---------------------------------------------
                Me.Controls.Add(PickListerCtrl)
                PickListerCtrl.Top = 0
                PickListerCtrl.Left = 0

                'perform the load logic
                '----------------------
                PickListerClass.ActionOnPickLister_Load(PickListerCtrl, Me)
            End If

            PickListerCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowGlobalSchedule()

            'ShowMainBackground(False)

            If GlobalSkedClass Is Nothing Then
                GlobalSkedClass = New cusBehaviorGlobalSked
                GlobalSkedCtrl = New cntGlobalSked
                GlobalSkedCtrl.SetReference(GlobalSkedClass)

                'add the GlobalSked container to the form
                '---------------------------------------------
                Me.Controls.Add(GlobalSkedCtrl)
                GlobalSkedCtrl.Top = 0
                GlobalSkedCtrl.Left = 0

                'perform the load logic
                '----------------------
                GlobalSkedClass.ActionOnGlobalSked_Load(GlobalSkedCtrl, Me)
            End If

            GlobalSkedCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowTemplateScreen()

            ShowMainBackground(False)

            If TemplateScreenClass Is Nothing Then
                TemplateScreenClass = New cusBehaviorTemplateScreen
                TemplateScreenCtrl = New cntTemplateScreen
                TemplateScreenCtrl.SetReference(TemplateScreenClass)

                'add the TemplateScreen container to the form
                '---------------------------------------------
                Me.Controls.Add(TemplateScreenCtrl)
                TemplateScreenCtrl.Top = 0
                TemplateScreenCtrl.Left = 0

                'perform the load logic
                '----------------------
                TemplateScreenClass.ActionOnTemplateScreen_Load(TemplateScreenCtrl, Me)
            End If

            TemplateScreenCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowAgencySettings()

            ShowMainBackground(False)

            If AgencySetClass Is Nothing Then
                AgencySetClass = New cusBehaviorAgencySet
                AgencySetCtrl = New cntAgencySet
                AgencySetCtrl.SetReference(AgencySetClass)

                'add the AgencySet container to the form
                '---------------------------------------------
                Me.Controls.Add(AgencySetCtrl)
                AgencySetCtrl.Top = 0
                AgencySetCtrl.Left = 0

                'perform the load logic
                '----------------------
                AgencySetClass.ActionOnAgencySet_Load(AgencySetCtrl, Me)
            End If

            AgencySetCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowModiRepoScreen()

            ShowMainBackground(False)

            If ModiRepoClass Is Nothing Then
                ModiRepoClass = New cusBehaviorModiRepo
                ModiRepoCtrl = New cntModiRepo
                ModiRepoCtrl.SetReference(ModiRepoClass)

                'add the ModiRepo container to the form
                '---------------------------------------------
                Me.Controls.Add(ModiRepoCtrl)
                ModiRepoCtrl.Top = 0
                ModiRepoCtrl.Left = 0

                'perform the load logic
                '----------------------
                ModiRepoClass.ActionOnModiRepo_Load(ModiRepoCtrl, Me)
            End If

            ModiRepoCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowEvaluations()

            'ShowMainBackground(False)

            If UnitEvalClass Is Nothing Then
                UnitEvalClass = New cusBehaviorUnitEval
                UnitEvalCtrl = New cntUnitEval
                UnitEvalCtrl.SetReference(UnitEvalClass)

                'add the UnitEval container to the form
                '---------------------------------------------
                Me.Controls.Add(UnitEvalCtrl)
                UnitEvalCtrl.Top = 0
                UnitEvalCtrl.Left = 0

                'perform the load logic
                '----------------------
                UnitEvalClass.ActionOnUnitEval_Load(UnitEvalCtrl, Me)
            End If

            UnitEvalCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowSecurity()

            ShowMainBackground(False)

            If SecurClass Is Nothing Then
                SecurClass = New cusBehaviorSecur
                SecurCtrl = New cntSecur
                SecurCtrl.SetReference(SecurClass)

                'add the Secur container to the form
                '---------------------------------------------
                Me.Controls.Add(SecurCtrl)
                SecurCtrl.Top = 0
                SecurCtrl.Left = 0

                'perform the load logic
                '----------------------
                SecurClass.ActionOnSecur_Load(SecurCtrl, Me)
            End If

            SecurCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowHousekeeping()

            HideCliWin()
            ShowMainBackground(True)

            If PurgeryClass Is Nothing Then
                PurgeryClass = New cusBehaviorPurgery
                PurgeryCtrl = New cntPurgery
                PurgeryCtrl.SetReference(PurgeryClass)

                'add the Purgery container to the form
                '---------------------------------------------
                Me.Controls.Add(PurgeryCtrl)
                PurgeryCtrl.Top = 0
                PurgeryCtrl.Left = 0

                'perform the load logic
                '----------------------
                PurgeryClass.ActionOnPurgery_Load(PurgeryCtrl, Me)
            End If

            PurgeryCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowSqlCommand()

            ShowMainBackground(False)

            If SqlCommandClass Is Nothing Then
                SqlCommandClass = New cusBehaviorSQLCommand
                SqlCommandCtrl = New cntSqlCommand
                SqlCommandCtrl.SetReference(SqlCommandClass)

                'add the SQLCommand container to the form
                '---------------------------------------------
                Me.Controls.Add(SqlCommandCtrl)
                SqlCommandCtrl.Top = 0
                SqlCommandCtrl.Left = 0

                'perform the load logic
                '----------------------
                SqlCommandClass.ActionOnSQLCommand_Load(SqlCommandCtrl, Me)
            End If

            SqlCommandCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowToExcelScreen()

            ShowMainBackground(False)

            If ToExcelClass Is Nothing Then
                ToExcelClass = New cusBehaviorToExcel
                ToExcelCtrl = New cntToExcel
                ToExcelCtrl.SetReference(ToExcelClass)

                'add the ToExcel container to the form
                '---------------------------------------------
                Me.Controls.Add(ToExcelCtrl)
                ToExcelCtrl.Top = 0
                ToExcelCtrl.Left = 0

                'perform the load logic
                '----------------------
                ToExcelClass.ActionOnToExcel_Load(ToExcelCtrl, Me)
            End If

            ToExcelCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowTransporter()

            ShowMainBackground(False)

            If TransporterClass Is Nothing Then
                TransporterClass = New cusBehaviorTransporter
                TransporterCtrl = New cntTransporter
                TransporterCtrl.SetReference(TransporterClass)

                'add the Transporter container to the form
                '---------------------------------------------
                Me.Controls.Add(TransporterCtrl)
                TransporterCtrl.Top = 0
                TransporterCtrl.Left = 0

                'perform the load logic
                '----------------------
                TransporterClass.ActionOnTransporter_Load(TransporterCtrl, Me)
            End If

            TransporterCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowDupLearnDB()

            ShowMainBackground(False)

            If DupLearnClass Is Nothing Then
                DupLearnClass = New cusBehaviorDupLearn
                DupLearnCtrl = New cntDupLearn
                DupLearnCtrl.SetReference(DupLearnClass)

                'add the DupLearn container to the form
                '---------------------------------------------
                Me.Controls.Add(DupLearnCtrl)
                DupLearnCtrl.Top = 0
                DupLearnCtrl.Left = 0

                'perform the load logic
                '----------------------
                DupLearnClass.ActionOnDupLearn_Load(DupLearnCtrl, Me)
            End If

            DupLearnCtrl.Visible = True
            Me.Visible = True


        End Sub

        Private Sub ShowCustomGraphs()

            ShowMainBackground(False)

            If AIGraphClass Is Nothing Then
                AIGraphClass = New cusBehaviorAIGraph
                AIGraphCtrl = New cntAIGraph
                AIGraphCtrl.SetReference(AIGraphClass)

                'add the AIGraph container to the form
                '---------------------------------------------
                Me.Controls.Add(AIGraphCtrl)
                AIGraphCtrl.Top = 0
                AIGraphCtrl.Left = 0

                'perform the load logic
                '----------------------
                AIGraphClass.ActionOnAIGraph_Load(AIGraphCtrl, Me)
            End If

            AIGraphCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowFootNotes()

            ShowMainBackground(False)

            If FnotesClass Is Nothing Then
                FnotesClass = New cusBehaviorFnotes
                FnotesCtrl = New cntFnotes
                FnotesCtrl.SetReference(FnotesClass)

                'add the Fnotes container to the form
                '---------------------------------------------
                Me.Controls.Add(FnotesCtrl)
                FnotesCtrl.Top = 0
                FnotesCtrl.Left = 0

                'perform the load logic
                '----------------------
                FnotesClass.ActionOnFnotes_Load(FnotesCtrl, Me)
            End If

            FnotesCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowAuditTrail()

            ShowMainBackground(False)

            If CaptureAuditTrailClass Is Nothing Then
                CaptureAuditTrailClass = New cusBehaviorCaptureAuditTrail
                CaptureAuditTrailCtrl = New cntCaptureAuditTrail
                CaptureAuditTrailCtrl.SetReference(CaptureAuditTrailClass)

                'add the CaptureAuditTrail container to the form
                '---------------------------------------------
                Me.Controls.Add(CaptureAuditTrailCtrl)
                CaptureAuditTrailCtrl.Top = 0
                CaptureAuditTrailCtrl.Left = 0

                'perform the load logic
                '----------------------
                CaptureAuditTrailClass.ActionOnCaptureAuditTrail_Load(CaptureAuditTrailCtrl, Me)
            End If

            CaptureAuditTrailCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowPPTscreen()

            ShowMainBackground(False)

            If ShowPPTClass Is Nothing Then
                ShowPPTClass = New cusBehaviorShowPPT
                ShowPPTCtrl = New cntShowPPT
                ShowPPTCtrl.SetReference(ShowPPTClass)

                'add the ShowPPT container to the form
                '---------------------------------------------
                Me.Controls.Add(ShowPPTCtrl)
                ShowPPTCtrl.Top = 0
                ShowPPTCtrl.Left = 0

                'perform the load logic
                '----------------------
                ShowPPTClass.ActionOnShowPPT_Load(ShowPPTCtrl, Me)
            End If

            ShowPPTCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowLogInLogOut()
            openclikey = 0
            Me.Visible = False
            RefreshMainMenu3()
            undrawcliwind()
            Me.PictureBox2.Visible = False
            Me.WebBrowser1.Visible = False
            Me.WebBrowser2.Visible = False
            Me.BackgroundImage = PPSmain.My.Resources.sqlrock
            Me.Label1.Visible = False
            Me.Label2.Visible = False
            Me.Label3.Visible = False
            Me.Label4.Visible = False
            Me.Label5.Visible = False
            Me.Label6.Visible = False
            Me.label10.Visible = False
            Me.label11.Visible = False
            Me.label12.Visible = False
            Me.label13.Visible = False
            Me.label14.Visible = False
            Me.label15.Visible = False
            Me.label16.Visible = False
            Me.label17.Visible = False
            Me.label20.Visible = False
            Me.label21.Visible = False
            Me.label22.Visible = False
            Me.label23.Visible = False
            Me.label24.Visible = False
            Me.label25.Visible = False
            Me.label26.Visible = False
            Me.label27.Visible = False
            Me.Visible = True
            LogInProc() 'ReLogIn()
        End Sub

        Private Sub ShowChangePassword()

            HideCliWin()

            If ChangePWClass Is Nothing Then
                ChangePWClass = New cusBehaviorChangePW
                ChangePWCtrl = New cntChangePassWord
                ChangePWCtrl.SetReference(ChangePWClass)

                'add the ChangePW container to the form
                '---------------------------------------------
                Me.Controls.Add(ChangePWCtrl)
                ChangePWCtrl.Top = 0
                ChangePWCtrl.Left = 0

                'perform the load logic
                '----------------------
                ChangePWClass.ActionOnChangePW_Load(ChangePWCtrl, Me)
            End If

            ChangePWCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowPlans()

            ShowMainBackground(False)

            If PlansClass Is Nothing Then
                PlansClass = New cusBehaviorPlans
                PlansCtrl = New cntPlans
                PlansCtrl.SetReference(PlansClass)

                'add the Plans container to the form
                '---------------------------------------------
                Me.Controls.Add(PlansCtrl)
                PlansCtrl.Top = 0
                PlansCtrl.Left = 0

                'perform the load logic
                '----------------------
                PlansClass.ActionOnPlans_Load(PlansCtrl, Me)
            End If

            PlansCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowServObj()

            ShowMainBackground(False)

            If ServObjClass Is Nothing Then
                ServObjClass = New cusBehaviorServObj
                ServObjCtrl = New cntServObj
                ServObjCtrl.SetReference(ServObjClass)

                'add the ServObj container to the form
                '---------------------------------------------
                Me.Controls.Add(ServObjCtrl)
                ServObjCtrl.Top = 0
                ServObjCtrl.Left = 0

                'perform the load logic
                '----------------------
                ServObjClass.ActionOnServObj_Load(ServObjCtrl, Me)
            End If

            ServObjCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowGoals()
            OpenObj(0).OpenObjName = ""
            OpenObj(1).OpenObjName = ""
            OpenObj(0).OpenObjNo = ""
            OpenObj(1).OpenObjNo = ""
            OpenObj(0).OpenObjKey = -1
            OpenObj(1).OpenObjKey = -1
            helpvect = "ADDOBJ"
            past = False
            ins = False
            clearspin = False
            del = False
            FromGoals = False
            FromAssess = False
            multibhvplans = False
            menume = False


            ShowMainBackground(False)

            If GoalsClass Is Nothing Then
                GoalsClass = New cusBehaviorGoals
                GoalsCtrl = New cntGoals
                GoalsCtrl.SetReference(GoalsClass)

                'add the Goals container to the form
                '---------------------------------------------
                Me.Controls.Add(GoalsCtrl)
                GoalsCtrl.Top = 0
                GoalsCtrl.Left = 0

                'perform the load logic
                '----------------------
                GoalsClass.ActionOnGoals_Load(GoalsCtrl, Me)
            End If

            GoalsCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowNursingCarePlanLibrary()

            ShowMainBackground(False)

            If NursingCarePlanLibClass Is Nothing Then
                NursingCarePlanLibClass = New cusBehaviorNursingCarePlanLib
                NursingCarePlanLibCtrl = New cntNursingCarePlanLib
                NursingCarePlanLibCtrl.SetReference(NursingCarePlanLibClass)

                'add the NursingCarePlanLib container to the form
                '---------------------------------------------
                Me.Controls.Add(NursingCarePlanLibCtrl)
                NursingCarePlanLibCtrl.Top = 0
                NursingCarePlanLibCtrl.Left = 0

                'perform the load logic
                '----------------------
                NursingCarePlanLibClass.ActionOnNursingCarePlanLib_Load(NursingCarePlanLibCtrl, Me)
            End If

            NursingCarePlanLibCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowNursingCarePlanComponentLibrary()

            ShowMainBackground(False)

            If NCPcomponentLibClass Is Nothing Then
                NCPcomponentLibClass = New cusBehaviorNCPComponentLib
                NCPcomponentLibCtrl = New cntNCPComponentLib
                NCPcomponentLibCtrl.SetReference(NCPcomponentLibClass)

                'add the NCPComponentLib container to the form
                '---------------------------------------------
                Me.Controls.Add(NCPcomponentLibCtrl)
                NCPcomponentLibCtrl.Top = 0
                NCPcomponentLibCtrl.Left = 0

                'perform the load logic
                '----------------------
                NCPcomponentLibClass.ActionOnNCPComponentLib_Load(NCPcomponentLibCtrl, Me)
            End If

            NCPcomponentLibCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowTrainingObjectives(ByVal z As Integer)
            TrainObjPage = TrainObjTitleRay(z)

            ShowMainBackground(False)

            If TrainObjClass Is Nothing Then
                TrainObjClass = New cusBehaviorTrainObj
                TrainObjCtrl = New cntTrainObj
                TrainObjCtrl.SetReference(TrainObjClass)

                'add the TrainObj container to the form
                '---------------------------------------------
                Me.Controls.Add(TrainObjCtrl)
                TrainObjCtrl.Top = 0
                TrainObjCtrl.Left = 0

                'perform the load logic
                '----------------------
                TrainObjClass.ActionOnTrainObj_Load(TrainObjCtrl, Me)
            End If

            TrainObjCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowCarePlans(ByVal CarePlanPage As String)
            'CarePlanPage = CarePlanTitleRay(z)
            'NurseingCarePlanForm = New CarePlans(CarePlanPage.Trim)

            ShowMainBackground(False)

            If CarePlansClass Is Nothing Then
                CarePlansClass = New cusBehaviorCarePlans
                CarePlansCtrl = New cntCarePlans
                CarePlansCtrl.SetReference(CarePlansClass)

                'add the CarePlans container to the form
                '---------------------------------------------
                Me.Controls.Add(CarePlansCtrl)
                CarePlansCtrl.Top = 0
                CarePlansCtrl.Left = 0

                'perform the load logic
                '----------------------
                CarePlansClass.ActionOnCarePlans_Load(CarePlansCtrl, Me, CarePlanPage)
            End If

            CarePlansCtrl.Visible = True
            Me.Visible = True
        End Sub

        Private Sub ShowBehaviorPlan()

            ShowMainBackground(False)

            If BhvPlanClass Is Nothing Then
                BhvPlanClass = New cusBehaviorBhvPlan
                BhvPlanCtrl = New cntBhvPlan
                BhvPlanCtrl.SetReference(BhvPlanClass)

                'add the BhvPlan container to the form
                '---------------------------------------------
                Me.Controls.Add(BhvPlanCtrl)
                BhvPlanCtrl.Top = 0
                BhvPlanCtrl.Left = 0

                'perform the load logic
                '----------------------
                BhvPlanClass.ActionOnBhvPlan_Load(BhvPlanCtrl, Me)
            End If

            BhvPlanCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowBehaviorDataEntry()

            ShowMainBackground(False)

            If BehaviorClass Is Nothing Then
                BehaviorClass = New cusBehaviorBehavior
                BehaviorCtrl = New cntBehavior
                BehaviorCtrl.SetReference(BehaviorClass)

                'add the Behavior container to the form
                '---------------------------------------------
                Me.Controls.Add(BehaviorCtrl)
                BehaviorCtrl.Top = 0
                BehaviorCtrl.Left = 0

                'perform the load logic
                '----------------------
                BehaviorClass.ActionOnBehavior_Load(BehaviorCtrl, Me)
            End If

            BehaviorCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowAbboutPPS()
           
            ShowMainBackground(False)

            If AboutPPSClass Is Nothing Then
                AboutPPSClass = New cusBehaviorAboutPPS
                AboutPPSCtrl = New cntAboutPPS
                AboutPPSCtrl.SetReference(AboutPPSClass)

                'add the AboutPPS container to the form
                '---------------------------------------------
                Me.Controls.Add(AboutPPSCtrl)
                AboutPPSCtrl.Top = 0
                AboutPPSCtrl.Left = 0

                'perform the load logic
                '----------------------
                AboutPPSClass.ActionOnAboutPPS_Load(AboutPPSCtrl, Me)
            End If

            AboutPPSCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub ShowAssessmentLibrary()

            ShowMainBackground(False)

            If AssessLibClass Is Nothing Then
                AssessLibClass = New cusBehaviorAssessLib
                AssessLibCtrl = New cntAssessLib
                AssessLibCtrl.SetReference(AssessLibClass)

                'add the AssessLib container to the form
                '---------------------------------------------
                Me.Controls.Add(AssessLibCtrl)
                AssessLibCtrl.Top = 0
                AssessLibCtrl.Left = 0

                'perform the load logic
                '----------------------
                AssessLibClass.ActionOnAssessLib_Load(AssessLibCtrl, Me)
            End If

            AssessLibCtrl.Visible = True
            Me.Visible = True

        End Sub

        Private Sub GenericMenuHandler(ByVal sender As Object, ByVal e As System.EventArgs)
            Dim isreportsmenu As Boolean
            isreportsmenu = False
            If Not ContainerOpen Then
                Try
                    If sender.parent.parent.Text = "Reports" Then
                        isreportsmenu = True
                    End If
                Catch ex As Exception
                    isreportsmenu = False
                End Try
                If isreportsmenu = True Then
                    ShowReports(sender)

                Else
                    Select Case sender.text.ToString.Trim
                        Case "Another Folder"
                            'ShowMainBackground(False)
                            HideCliWin()
                            FindCliCtrl.Visible = True
                            Me.Visible = True

                        Case "Open Folder"
                            ShowFindCli()

                        Case "Close Folder"
                            ClientClosed()

                        Case "New Folder"
                            HideCliWin()
                            openclikey = 0  ' Why?  this doesn't seem correct
                            ShowCliScres()

                            ' People - Key Information sub menu
                        Case "Key Information"
                            HideCliWin()
                            CliScresPage = "KeyInfo"
                            ShowCliScres()

                        Case "Health"
                            HideCliWin()
                            CliScresPage = "Health"
                            ShowCliScres()

                        Case "Behavior"
                            HideCliWin()
                            CliScresPage = "Behavior"
                            ShowCliScres()

                        Case "Skills"
                            HideCliWin()
                            CliScresPage = "Skills"
                            ShowCliScres()

                        Case "Social Work"
                            HideCliWin()
                            CliScresPage = "SocialWrk"
                            ShowCliScres()

                        Case "DSM-IV Diagnoses"
                            HideCliWin()
                            CliScresPage = "dsm4Diag"
                            ShowCliScres()

                        Case "Income/Financial"
                            HideCliWin()
                            CliScresPage = "IncFin"
                            ShowCliScres()

                        Case "Accounts/Assets"
                            HideCliWin()
                            CliScresPage = "AcctAsset"
                            ShowCliScres()

                            ' People - Supports submenu
                        Case "Ongoing Supports"
                            HideCliWin()
                            CliScresPage = "Supports"
                            ShowCliScres()

                        Case "Family/Contacts"
                            HideCliWin()
                            CliScresPage = "Contacts"
                            ShowCliScres()

                        Case "Team Members"
                            HideCliWin()
                            CliScresPage = "TeamMbrs"
                            ShowCliScres()

                        Case "Medication"
                            HideCliWin()
                            CliScresPage = "Meds"
                            ShowCliScres()

                        Case "Schedule"
                            HideCliWin()
                            CliScresPage = "Sched"
                            ShowCliScres()

                        Case "Assistive Devices"
                            CliScresPage = "AssisDev"
                            HideCliWin()
                            ShowCliScres()

                            ' People - Vision for the Future sub memu
                        Case "Living Arrangement"
                            VisiPage = "Home"
                            ShowVision()

                        Case "Primary Activity"
                            VisiPage = "Work"
                            ShowVision()

                        Case "Friends"
                            VisiPage = "Friends"
                            ShowVision()

                        Case "Fun"
                            VisiPage = "Fun"
                            ShowVision()

                        Case "Learning"
                            VisiPage = "Learning"
                            ShowVision()

                        Case "Other Areas"
                            VisiPage = "Other"
                            ShowVision()

                            'Documentations Menu
                        Case "My To-Do List"
                            svonebrow = "staffonly"
                            ShowToDoList()

                        Case "All Folders"
                            svonebrow = "staffonly"
                            ShowToDoList()

                        Case "Behavior Data Entry"
                            ShowBehaviorDataEntry()

                            'ElseIf sender.text = "Reviews" Then
                            '    Dim ReviewForm As New Reviews.Reviews
                            '    ReviewForm.ShowDialog()

                        Case "Accidents and Incidents"
                            ShowAI()

                        Case "Event Log"
                            ShowEventLog()

                        Case "Recommendations"
                            ShowRecommendations()

                        Case "To dotNET"
                            Me.Close()

                        Case "Change Passwords"
                            ShowChangePassword()

                            ' Information menu
                            'ElseIf sender.Text.trim = "PPS Information" Then
                            '    Dim PPSUserInfoForm As New PPSUserInfo.PPSUserInfo
                            '    PPSUserInfoForm.ShowDialog()
                            '    PPSUserInfoForm.Dispose()

                        Case "About PPS"
                            HideCliWin()
                            ShowAbboutPPS()

                        Case "Internet Address"
                            RevealIP()

                        Case "PPSEE Help"
                            Dim PPSHelpForm As New PPSHelp
                            PPSHelpForm.ShowDialog()
                            PPSHelpForm.Dispose()
                            Dim FilName As String = "PPSHELP.htm"
                            Dim RunStr As String = addbs(progpath) + "PPSHELP.chm::/" + FilName
                            'foxhwnd = GetActiveWindow() '&& get the window handle of this window
                            Dim GotHelp As Boolean = True
                            'wc = HtmlHelp(foxhwnd,runstr,0x0000,0x0000)

                        Case "ICF/MR and HIPAA Regulations"
                            Dim FedRegsForm As New FedRegs
                            FedRegsForm.ShowDialog()
                            FedRegsForm.Dispose()

                            ' Library menu
                        Case "Assessment Library"
                            ShowAssessmentLibrary()

                        Case "Master Plan Folders"
                            ShowMasterPlanFolder()

                        Case "Program Library"
                            ShowProgramLibrary()

                        Case "Behavior Libraries"
                            ShowBehaviorLibrary()

                        Case "Data Entry and Progress Notes"
                            Dim DataEntForm As New DataEnt
                            Dim FormFound As Boolean
                            FormFound = False
                            Dim z As Integer
                            For z = 0 To TrainObjTitleRay.GetUpperBound(0)
                                If sender.Text = TrainObjTitleRay(z) Then
                                    Dim daObjNoNam As New OdbcDataAdapter
                                    Dim dsObjNoNam As New DataSet
                                    Dim q As String = "select obj_key, objno, progtitle from objectiv where client_key=" + openclikey.ToString.Trim + " and rtrim(objno) + ' ' + rtrim(progtitle) = " + TrainObjTitleRay(z)
                                    oCmd.CommandText = q
                                    daObjNoNam.SelectCommand = oCmd
                                    Try
                                        daObjNoNam.Fill(dsObjNoNam, "ObjNoNam")
                                        If dsObjNoNam.Tables("ObjNoNam").Rows.Count > 0 Then
                                            OpenObjKey = dsObjNoNam.Tables("ObjNoNam").Rows(0).Item(0)
                                            OpenObjNo = dsObjNoNam.Tables("ObjNoNam").Rows(0).Item(1)
                                            OpenObjNam = dsObjNoNam.Tables("ObjNoNam").Rows(0).Item(2)
                                        Else
                                            OpenObjKey = -9
                                            OpenObjNo = ""
                                            OpenObjNam = ""
                                        End If
                                    Catch ex As Exception
                                        MsgBox("oops")
                                    End Try
                                    FormFound = True
                                    DataEntForm.ShowDialog()
                                    DataEntForm.Dispose()
                                    Exit For
                                End If
                            Next

                            ' Agency menu
                        Case "Census"
                            ShowCensus()

                        Case "Service Providers"
                            ShowProviders()

                        Case "Staff"
                            ShowStaff()

                        Case "Export ICF/MR Billing Data"
                            ShowBillingExportP1()

                        Case "Export Billing Clients"
                            ShowExportBillClients()

                        Case "Start EZClaim Server"
                            Dim StartEZClaimServerForm As New StartEZClaimServer
                            StartEZClaimServerForm.ShowDialog()
                            StartEZClaimServerForm.Dispose()

                        Case "Export Wavier Billing Data"
                            ShowBillingExportP2()

                        Case "Setup Default Billing"
                            ShowBillDefaults()

                        Case "Group Attendance Setup"
                            ShowBillGroups()

                        Case "Record Attendance"
                            ShowAttendance()

                        Case "Modify Picklist"
                            ShowPickLister()

                        Case "Clobal Schedule"
                            ShowGlobalSchedule()

                        Case "ISP Template"
                            TemplateScreenPage = 0
                            ShowTemplateScreen()

                        Case "Behavior Template"
                            TemplateScreenPage = 2
                            ShowTemplateScreen()

                        Case "Review Template"
                            TemplateScreenPage = 1
                            ShowTemplateScreen()

                        Case "Agency Settings"
                            ShowAgencySettings()


                            'ElseIf sender.Text = "Administrative Units" Then
                            '        Dim AdminUnitForm As New AdminUnit.AdminUnit
                            '        AdminUnitForm.ShowDialog()
                            '        AdminUnitForm.Dispose()

                        Case "Service Unit Evaluations"
                            ShowEvaluations()

                        Case "Staff Evaluations"
                            ShowEvaluations()

                        Case "Security"
                            ShowSecurity()

                            ' Data Management menu
                            'ElseIf sender.Text.trim = "Data Browser" Then
                            '        Dim DataBrowForm As New DataBrow.DataBrow
                            '        DataBrowForm.ShowDialog()
                            '        DataBrowForm.Dispose()

                        Case "Modify Reports Menu"
                            ShowModiRepoScreen()

                        Case "Housekeeping"
                            ShowHousekeeping()

                        Case "Execute SQL Command"
                            ShowSqlCommand()

                        Case "Excel Gateway"
                            ShowToExcelScreen()

                        Case "Transfer Utility"
                            ShowTransporter()

                        Case "Duplicate Learn Database"
                            ShowDupLearnDB()

                        Case "Custom Graphs"
                            ShowCustomGraphs()

                            'ElseIf sender.Text.trim = "Local Administration" Then
                            '    Dim AdminTaskForm As New AdminTask
                            '        AdminTaskForm.ShowDialog()
                            '        AdminTaskForm.Dispose()

                        Case "Update DB Documentation"
                            ShowFootNotes()

                        Case "Update Audit Trail"
                            ShowAuditTrail()

                            ' PPS Slide Shows menu
                            'on selection bar 1 of slides do showPPT with "PPSEESlideShow.ppt"
                        Case "Introduction to PPS Menu Items"
                            ShowPPTPage = "PPSEESlideShow.ppt"
                            ShowPPTscreen()

                            'on selection bar 2 of slides do showPPT with "UsingthePPSEELearnDirectory.ppt"
                        Case "Entering the PPS Learn Directory"
                            ShowPPTPage = "UsingthePPSEELearnDirectory.ppt"
                            ShowPPTscreen()

                            'on selection bar 3 of slides do showPPT with "requestingPPSEEHelp.ppt"
                        Case "Getting help while running the PPS"
                            ShowPPTPage = "requestingPPSEEHelp.ppt"
                            ShowPPTscreen()

                            'on selection bar 4 of slides do showPPT with "AddingaPersonalGoaltoPPSEE.ppt"
                        Case "Adding a Personal Goal"
                            ShowPPTPage = "AddingaPersonalGoaltoPPSEE.ppt"
                            ShowPPTscreen()

                            'on selection bar 5 of slides do showPPT with "Completingato-dolistitemforPPSEE.ppt"
                        Case "Completing a 'To-Do' List Item"
                            ShowPPTPage = "Completingato-dolistitemforPPSEE.ppt"
                            ShowPPTscreen()

                            'on selection bar 6 of slides do showPPT with "AssigningnewserviceobjectivesforPPSEE.ppt"
                        Case "Assigning a New Service Objective"
                            ShowPPTPage = "AssigningnewserviceobjectivesforPPSEE.ppt"
                            ShowPPTscreen()

                            'on selection bar 7 of slides do showPPT with "CompletingaServiceObjective2.ppt"
                        Case "Completing a Service Objective"
                            ShowPPTPage = "CompletingaServiceObjective2.ppt"
                            ShowPPTscreen()

                            'on selection bar 8 of slides do showPPT with "Visionforthefuture2.ppt"
                        Case "Developing a Vision for the Future"
                            ShowPPTPage = "Visionforthefuture2.ppt"
                            ShowPPTscreen()

                            'on selection bar 9 of slides do showPPT with "AssigningaTrainingObjectivePPSEE.ppt"
                        Case "Assigning a New Training Program"
                            ShowPPTPage = "AssigningaTrainingObjectivePPSEE.ppt"
                            ShowPPTscreen()

                            'on selection bar 10 of slides do showPPT with "AddingDataandCreatingaProgressNote2.ppt"
                        Case "Adding Data and Creating a Progress Note"
                            ShowPPTPage = "AddingDataandCreatingaProgressNote2.ppt"
                            ShowPPTscreen()

                            'on selection bar 11 of slides do showPPT with "PrintingProgressNotes2.ppt"
                        Case "Printing Progress Notes"
                            ShowPPTPage = "PrintingProgressNotes2.ppt"
                            ShowPPTscreen()

                            'on selection bar 12 of slides do showPPT with "CompletingamonthlyreviewPPSEE.ppt"
                        Case "Creating a Review"
                            ShowPPTPage = "CompletingamonthlyreviewPPSEE.ppt"
                            ShowPPTscreen()

                            'on selection bar 13 of slides do showPPT with "AddingaProgramtotheLibrary2.ppt"
                        Case "Adding aTraining Program to the Library"
                            ShowPPTPage = "AddingaProgramtotheLibrary2.ppt"
                            ShowPPTscreen()

                            'on selection bar 14 of slides do showPPT with "EnteringPLanInformation2.ppt"
                        Case "Entering Information for a new Plan"
                            ShowPPTPage = "EnteringPLanInformation2.ppt"
                            ShowPPTscreen()

                            'on selection bar 15 of slides do showPPT with "MergingaNewPlan2.ppt"
                        Case "Merging a New Plan"
                            ShowPPTPage = "MergingaNewPlan2.ppt"
                            ShowPPTscreen()


                            ' Utilities Menu
                        Case "Log In/Out"
                            ShowLogInLogOut()

                        Case "Change Password"
                            ShowChangePassword()

                        Case "Change Server"
                            ShowLogInLogOut()

                        Case Else
                            'ElseIf sender.Text = openclifname + "'s " + refertoplan + "'s" Then
                            'ElseIf sender.Text = IIf(Not openfirst Is Nothing, "", openfirst.Trim) + "'s " + ReferToPlan + "'s" Then
                            If sender.Text.contains(ReferToPlan + "'s") Then
                                ShowPlans()

                                'ElseIf sender.Text = "My To-Do List" Then
                                '    Dim ObjForm As New nsel6.Nsel6
                                '    ObjForm.ShowDialog()
                                '
                                ' People menu - Service Objectives

                            ElseIf sender.text.IndexOf("Service Objective") > 0 Then
                                ShowServObj()

                                ' People menu - Personal Goals
                            ElseIf sender.text.IndexOf("Personal Goals") > 0 Then
                                ShowGoals()

                                'ElseIf sender.text.IndexOf("Behavior Plan") > 0 Then
                                '    ShowMainBackground(False)
                                '    Dim BehaviorForm As New BhvPlan
                                '    BehaviorForm.ShowDialog()
                                '    ShowMainBackground(True)

                                'ElseIf sender.Text = openfirst.Trim + "'s " + " Folders" Then

                            ElseIf sender.Text.contains(" Folders") Then
                                svonebrow = ""
                                ShowToDoList()

                            ElseIf sender.Text.trim = ReferToCP.Trim + " Library" Then
                                ShowNursingCarePlanLibrary()

                            ElseIf sender.Text.trim = ReferToCP + " Component Library" Then
                                ShowNursingCarePlanComponentLibrary()

                            Else

                                ' See if a training objective was selected
                                Dim FormFound As Boolean
                                FormFound = False
                                Dim z As Integer
                                If sender.parent.Text.ToString.ToLower.IndexOf("training objective") >= 0 Then 'Not FormFound Then
                                    For z = 0 To TrainObjTitleRay.GetUpperBound(0)
                                        If sender.Text = TrainObjTitleRay(z) Then
                                            If sender.text.tolower.indexof("past") >= 0 Then
                                                past = True
                                            Else
                                                past = False
                                            End If
                                            FormFound = True

                                            ShowTrainingObjectives(z)

                                            Exit For
                                        End If
                                    Next
                                End If
                                'see if Nursing Care Plans was selected
                                If Not FormFound And sender.parent.text.ToString.ToLower.IndexOf(ReferToCP.ToLower) >= 0 Then
                                    past = False
                                    For z = 0 To CarePlanTitleRay.GetUpperBound(0)
                                        If sender.Text = CarePlanTitleRay(z) Then
                                            FormFound = True

                                            ShowCarePlans(CarePlanTitleRay(z))
                                            Exit For
                                        End If
                                    Next
                                    If Not FormFound Then
                                        If sender.text.tolower.indexof("past") >= 0 Then
                                            past = True
                                            FormFound = True

                                            ShowCarePlans("past")

                                        Else
                                            If sender.text.tolower.indexof("add") >= 0 Then
                                                past = False
                                                FormFound = True

                                                ShowCarePlans("add")

                                            End If

                                        End If
                                    End If
                                End If
                                If Not FormFound And sender.parent.Text.ToString.ToLower.IndexOf("behavior plan") >= 0 Then 'Not FormFound Then
                                    For z = 0 To TrainObjTitleRay.GetUpperBound(0)
                                        If sender.Text = TrainObjTitleRay(z) Then
                                            If sender.text.tolower.indexof("past") >= 0 Then
                                                past = True
                                            Else
                                                past = False
                                            End If
                                            FormFound = True

                                            ShowBehaviorPlan()
                                            Exit For
                                        End If
                                    Next
                                End If

                            End If
                    End Select
                End If
            End If
        End Sub
        Friend Sub HideCliWin()
            Me.PictureBox2.Visible = False
            Me.WebBrowser1.Visible = False
            Me.WebBrowser2.Visible = False

        End Sub
        Friend Sub ShowCliWin()
            Me.PictureBox2.Visible = True
            Me.WebBrowser1.Visible = True
            Me.WebBrowser2.Visible = True

        End Sub
        Public Sub undrawcliwind()
            PictureBox1.Visible = True
            PictureBox2.Visible = False
            WebBrowser1.Visible = False
            WebBrowser2.Visible = False
        End Sub

        Public Sub drawcliwind()
            PictureBox1.Visible = False
            PictureBox2.Visible = True
            WebBrowser1.Visible = True
            WebBrowser2.Visible = True
            Dim daCliInfo As New OdbcDataAdapter
            Dim dsCliInfo As New DataSet
            Try
                Dim oConnection As New OdbcConnection(strconn)
                oConnection = getconn()
                oCmd.CommandText = "SELECT RTRIM(LNAME)+', '+rtrim(fname)+rtrim(' '+MNAME) AS CLIFULL, fname as CLIFNAME, CLIENT_KEY, PICTURE, PICTUREEXT, IS_CURRENT,DELDATE FROM CLIENTS WHERE CLIENT_KEY=" & openclikey.ToString.Trim
                daCliInfo.SelectCommand = oCmd
                daCliInfo.Fill(dsCliInfo, "Clients")
                dropconn(oConnection)
            Catch ex As Exception
                MsgBox("Error: Unable to access CLIENTS. " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly, "Select from Sysinfo")
            End Try
            Dim RowCli As DataRow
            For Each RowCli In dsCliInfo.Tables("Clients").Rows
                Dim ms As New MemoryStream
                ms.Write(RowCli("PICTURE"), 0, RowCli("PICTURE").Length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                Me.PictureBox2.Image = imager
                Me.Text = RowCli("CLIFULL").ToString.Trim
            Next
            drawgoals()
            drawmog()
        End Sub

        Private Sub drawgoals()
            'local(oClients, cliq, oPlans, oContacts, namewind, sayit, wc)
            Dim oConnection As New OdbcConnection(strconn)
            getconn()
            'If permitted("GOALS", "SELECT") Then
            Dim daGoals As New OdbcDataAdapter
            Dim dsGoals As New DataSet
            Try
                oCmd.CommandText = "select goalno, title, persongoal, amplified, goalprio, goal_key from goals where client_key = " & openclikey.ToString.Trim & " order by goalno"
                daGoals.SelectCommand = oCmd
                daGoals.Fill(dsGoals, "CliGoals")
            Catch ex As Exception
                MsgBox("Error: Unable to access client's goals - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            Dim goalwind As String = ""
            Dim RowGoal As DataRow
            If dsGoals.Tables("CliGoals").Rows.Count > 0 Then
                'goalwind = "<html><head></head><body style=" & Chr(34) & "font: " & picklistmedm.ToString.Trim & "pt Arial" & Chr(34) & "><b><u><large><center><p style=" & Chr(34) & "font:" & (defasize * 1.4).ToString.Trim & "pt Arial" & Chr(34) & ">Personal Goals</style></u></b></large></center></p>"
                goalwind = "<html><head><style text=" & Chr(34) & "text/css" & Chr(34) & " ><!-- H1 {font-size:24pt; font-type:" & Chr(34) & "Arial" & Chr(34) & "} P {font-size:18pt; font-type:" & Chr(34) & "Arial" & Chr(34) & "}--></style></head><body><H1><b><u><large><center>Personal Goals</u></b></large></center></p></H1>"
                For Each RowGoal In dsGoals.Tables("cligoals").Rows
                    goalwind = goalwind & "<P><b>Goal No: </b>" & RowGoal("goalno").ToString.Trim & "&nbsp;&nbsp;<b>Title: </b>" & RowGoal("title").ToString.Trim & "<br></P>"
                    If RowGoal("persongoal").ToString.Trim.Length = 0 Then
                        goalwind = goalwind & "<p style=" & Chr(34) & "color: #0000C0" & Chr(34) & ">" & RowGoal("persongoal").ToString.Trim & "</p>"
                    Else
                        goalwind = goalwind & "<p style=" & Chr(34) & "color: #0000C0" & Chr(34) & ">" & RowGoal("amplified").ToString.Trim & "</p>"
                    End If
                    goalwind = goalwind & "<div style=" & Chr(34) & "margin:5%" & Chr(34) & "><P><b>Priority: </b>" & RowGoal("goalprio").ToString.Trim & "<br>"
                    Dim daRecommend As New OdbcDataAdapter
                    Dim dsRecommend As New DataSet
                    Try
                        oCmd.CommandText = "select objectiv.status,objectiv.objno,rtype,tobj_key, sobj_key, title, recommendations.sequence from recommendations join objectiv on objectiv.obj_key=recommendations.tobj_key where recommendations.goal_key = " & RowGoal("goal_key").ToString.Trim & " order by recommendations.sequence"
                        daRecommend.SelectCommand = oCmd
                        daRecommend.Fill(dsRecommend, "Recommend")
                    Catch ex As Exception
                        Dim errMsg As String
                        errMsg = "Error selecting Recommendation for Goal - " & RowGoal("goal_key").ToString.Trim & " for client key - " & openclikey.ToString.Trim & Chr(13) & Chr(10)
                        errMsg = errMsg & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source
                        MsgBox(errMsg, MsgBoxStyle.OkOnly, "Error selecting Recommendations")
                    End Try
                    Dim RowRec As DataRow
                    If dsRecommend.Tables("Recommend").Rows.Count > 0 Then
                        For Each RowRec In dsRecommend.Tables("Recommend").Rows
                            Dim RecType As String
                            RecType = RowRec("rtype").ToString.Trim.Substring(0, 5)
                            Select Case RecType
                                Case "Train"
                                    Dim daObjectv As New OdbcDataAdapter
                                    Dim dsObjectv As New DataSet
                                    Try
                                        oCmd.CommandText = "select progtitle,objno from objectiv where obj_key = " & RowRec("tobj_key").ToString.Trim
                                        daObjectv.SelectCommand = oCmd
                                        daObjectv.Fill(dsObjectv, "Objectv")
                                    Catch ex As Exception
                                        Dim errMsg As String
                                        errMsg = "Error Selecting an Objective for Goal - " & RowGoal("goal_key").ToString.Trim & " for client key - " & openclikey.ToString.Trim & Chr(13) & Chr(10)
                                        errMsg = errMsg & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source
                                        MsgBox(errMsg, MsgBoxStyle.OkOnly, "Error selecting Objective")
                                    End Try
                                    If dsObjectv.Tables("Objectv").Rows.Count > 0 Then
                                        Dim RowObj As DataRow
                                        For Each RowObj In dsObjectv.Tables("Objectv").Rows
                                            goalwind = goalwind & "<b>Skill " + RowObj("objno").ToString.Trim & ": </b>" + RowObj("progtitle").ToString.Trim + "<br>"
                                        Next
                                    Else
                                        Dim ts As String
                                        ts = " " & RowRec("objno").ToString.Trim
                                        goalwind = goalwind & "<b>Skill" & ts.Trim & ": </b>" & RowRec("title").ToString.Trim & "<br>"
                                    End If
                                Case "Servi"
                                    Dim daServObj As New OdbcDataAdapter
                                    Dim dsServObj As New DataSet
                                    Try
                                        oCmd.CommandText = "select objno,title from servobj where plan_key<=0 and servobj_key = " & RowRec("sobj_key").ToString.Trim
                                        daServObj.SelectCommand = oCmd
                                        daServObj.Fill(dsServObj, "Servobj")
                                    Catch ex As Exception
                                        Dim errMsg As String
                                        errMsg = "Error Selecting an Service Objective for Goal - " & RowGoal("goal_key").ToString.Trim & " for client key - " & openclikey.ToString.Trim & Chr(13) & Chr(10)
                                        errMsg = errMsg & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source
                                        MsgBox(errMsg, MsgBoxStyle.OkOnly, "Error selecting Objective")
                                    End Try
                                    If dsServObj.Tables("Servobj").Rows.Count > 0 Then
                                        Dim RowServObj As DataRow
                                        For Each RowServObj In dsServObj.Tables("Servobj").Rows
                                            Dim ts As String
                                            ts = " " & RowServObj("objno").ToString.Trim
                                            goalwind = goalwind & "<b>Support" & ts.Trim & ": </b>" & RowServObj("title").ToString.Trim & "<br>"
                                        Next
                                    Else
                                        Dim ts As String
                                        ts = " " & RowRec("objno").ToString.Trim
                                        goalwind = goalwind & "<b>Support" & ts.Trim & ": </b>" + RowRec("title").ToString.Trim & "<br>"
                                    End If
                                Case Else
                                    Dim ts As String
                                    ts = " " & RowRec("objno").ToString.Trim
                                    goalwind = goalwind + "<b>Future" & ts.Trim & ": </b>" & RowRec("title").ToString.Trim & "<br>"
                            End Select
                        Next
                        goalwind = goalwind + "</P></div><br>"
                    End If
                Next
            Else
                'goalwind = "<html><head></head><body style=" & Chr(34) & "font: " & picklistmedm.ToString.Trim & "pt Arial" & Chr(34) & "><b><u><large><center><p style=" & Chr(34) & "font: " & (defasize * 1.4).ToString.Trim & "pt Arial" & Chr(34) & ">Skills, Services and Supports</style></u></b></large></center></p>"
                'goalwind = "<html><head></head><body style=" & Chr(34) & "font: " & picklistmedm.ToString.Trim & "pt Arial" & Chr(34) & "><b><u><large><center><p style=" & Chr(34) & "font: " & (defasize * 2.4).ToString.Trim & "pt Arial" & Chr(34) & ">Skills, Services and Supports</style></u></b></large></center></p>"
                goalwind = "<html><head><style text=" & Chr(34) & "text/css" & Chr(34) & " ><!-- H1 {font-size:24pt; font-type:" & Chr(34) & "Arial" & Chr(34) & "} P {font-size:18pt; font-type:" & Chr(34) & "Arial" & Chr(34) & "}--></style></head><body><H1><b><u><large><center>Skills, Services and Supports</u></b></large></center></p></H1>"
                Dim daObjectv As New OdbcDataAdapter
                Dim dsObjectv As New DataSet
                Try
                    oCmd.CommandText = "select objno,progtitle,condition,objective,criteria,target,iwill from objectiv,sysinfo where client_key = " & openclikey.ToString.Trim & " and is_current=1 order by objno"
                    daObjectv.SelectCommand = oCmd
                    daObjectv.Fill(dsObjectv, "Objectv")
                Catch ex As Exception
                    Dim errMsg As String
                    errMsg = "Error Selecting an Training Objective for client key - " & openclikey.ToString.Trim & Chr(13) & Chr(10)
                    errMsg = errMsg & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source
                    MsgBox(errMsg, MsgBoxStyle.OkOnly, "Error selecting Objective")
                End Try
                If dsObjectv.Tables("Objectv").Rows.Count > 0 Then
                    Dim RowObj As DataRow
                    Dim ct As String
                    Dim objtemp As String
                    For Each RowObj In dsObjectv.Tables("Objectv").Rows
                        goalwind = goalwind & "<P><b>Training Objective " & RowObj("objno").ToString.Trim & ": </b>" & RowObj("progtitle").ToString.Trim & "<br></P>"
                        ct = RowObj("criteria").ToString.Trim
                        '    snipperiod=iif(right(trim(ct),1)='.',subs(ct,1,len(trim(ct))-1),trim(ct))
                        ct = ct.Replace(".", "")
                        objtemp = pronoun(opengender, RowObj("condition").ToString.Trim) & ", " & IIf(RowObj("iwill").ToString.Trim = "I", "I ", (openfirst.Trim & " ")) & pronoun(opengender, RowObj("objective").ToString.Trim) & " " & pronoun(opengender, ct)
                        objtemp = objtemp & " by " & DatePart(DateInterval.Month, RowObj("target").todate).ToString.Trim & " " & DatePart(DateInterval.Day, RowObj("target").todate).ToString.Trim & ", " & DatePart(DateInterval.Year, RowObj("target").todate).ToString.Trim & ".<br>"
                        goalwind = goalwind & "<P>" & objtemp & "<br></P>"
                    Next
                End If
                Dim daServObj As New OdbcDataAdapter
                Dim dsServObj As New DataSet
                Try
                    oCmd.CommandText = "select objno,objective,target,notes,title from servobj where (comptype='O' or comptype=' ') and plan_key<=0 and client_key = " & openclikey.ToString.Trim & " order by objno"
                    daServObj.SelectCommand = oCmd
                    daServObj.Fill(dsServObj, "Servobj")
                Catch ex As Exception
                    Dim errMsg As String
                    errMsg = "Error Selecting a Service Objective for client key - " & openclikey.ToString.Trim & Chr(13) & Chr(10)
                    errMsg = errMsg & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source
                    MsgBox(errMsg, MsgBoxStyle.OkOnly, "Error selecting Objective")
                End Try
                If dsServObj.Tables("ServObj").Rows.Count > 0 Then
                    Dim RowServObj As DataRow
                    Dim objtemp As String
                    For Each RowServObj In dsServObj.Tables("ServObj").Rows
                        goalwind = goalwind & "<b>Service Objective " & RowServObj("objno").ToString.Trim & ": </b>" & RowServObj("title").ToString.Trim + "<br>"
                        objtemp = RowServObj("objective").ToString.Trim & " by " & DatePart(DateInterval.Month, RowServObj("target").todate).ToString.Trim & " " & DatePart(DateInterval.Day, RowServObj("target").todate).ToString.Trim & ", " & DatePart(DateInterval.Year, RowServObj("target").todate).ToString.Trim
                        objtemp = objtemp & ".  " & +IIf("" = RowServObj("notes").ToString.Trim, "", "<br>" & RowServObj("notes").ToString.Trim) & "<br>"
                        goalwind = goalwind & "<P>" & objtemp & "<br><P>"
                    Next
                End If
            End If
            goalwind = goalwind + "</body></html>"

            'Dim doc As mshtml.HTMLDocument
            WebBrowser1.Navigate("about::blank")
            Me.WebBrowser1.DocumentText = goalwind
            'doc = DirectCast(Me.WebBrowser2.Document, mshtml.HTMLDocument)
            'doc.Script.document.clear()
            'doc.Script.document.write(goalwind)
            'doc.Script.document.close()
            dropconn(oConnection)

        End Sub
        Private Sub drawmog()
            'local(oClients, cliq, oPlans, oContacts, namewind, sayit, wc)
            Dim oConnection As New OdbcConnection(strconn)
            getconn()
            Dim daCliInfo As New OdbcDataAdapter
            Dim dsCliInfo As New DataSet
            Dim namewind As String = ""
            Dim CliInfoRow As DataRow
            Dim ClientAge As Integer
            'planandcontact=permitted("PLANS","SELECT")  and  permitted("CONTACTS","SELECT")
            'If planandcontact Then
            Try
                Dim cliq As String
                cliq = "select clients.ssn,clients.clientno,rtrim(fname)+rtrim(' '+mname)+' '+rtrim(lname) as clifullname, datediff(year,clients.birthday,getdate()) as agept, rtrim(staff.ffirst)+rtrim(' '+staff.middle)+' '+rtrim(staff.llast) as casemann, "
                cliq = cliq & "clients.location, clients.physician, clients.medalert from clients left outer join staff on clients.resp_key = staff.staff_key where client_key = " + openclikey.ToString.Trim
                oCmd.CommandText = cliq
                daCliInfo.SelectCommand = oCmd
                daCliInfo.Fill(dsCliInfo, "CliInfo")
            Catch ex As Exception
                MsgBox("Error: Unable to access Client Goals - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            If dsCliInfo.Tables("CliInfo").Rows.Count > 0 Then
                For Each CliInfoRow In dsCliInfo.Tables("CliInfo").Rows
                    ClientAge = CliInfoRow("agept")
                    'namewind = "<html><head></head><body style=font: " & Chr(34) & picklistmedm.ToString.Trim & "pt Arial><large>" & Chr(34) & "<b>Name: </b>" & openfirst.Trim & " " & (openmiddle.Trim & " " & openlast.Trim).ToString.Trim & "</large><br>"
                    namewind = "<html><head><style text=" & Chr(34) & "text/css" & Chr(34) & " ><!-- H1 {font-size:24pt; font-type:" & Chr(34) & "Arial" & Chr(34) & "} P {font-size:18pt; font-type:" & Chr(34) & "Arial" & Chr(34) & "}--></style></head><body><large><p><b>Name: </b>" & CliInfoRow("clifullname").Trim & "</large><br>"
                    namewind = namewind & "<large><b>Person #: </b>" & CliInfoRow("clientno").Trim & "</large><br>"
                    namewind = namewind & "<large><b>SSN: </b>" & CliInfoRow("ssn").ToString.Trim & "</large><br>"
                    namewind = namewind & "<large><b>Case Manager: </b>" & CliInfoRow("casemann").ToString.Trim & "</large><br>"
                    namewind = namewind & "<large><b>Location: </b>" & CliInfoRow("location").ToString.Trim + "</large><br>"
                Next
                'planandcontact=permitted("PLANS","SELECT")  and  permitted("CONTACTS","SELECT")
                'If planandcontact Then
                Dim daPlans As New OdbcDataAdapter
                Dim dsPlans As New DataSet
                Try
                    oCmd.CommandText = "select top 1 plans.effective, datename(m,plans.effective) + ' ' +datename(d,plans.effective)+', '+datename(yyyy,plans.effective) as effdt from plans where client_key=" & openclikey.ToString.Trim & " order by effective desc"
                    daPlans.SelectCommand = oCmd
                    daPlans.Fill(dsPlans, "Plans")
                Catch ex As Exception
                    MsgBox("Error: Unable to access Plans for client=" & openclikey.ToString.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
                End Try
                Dim daContacts As New OdbcDataAdapter
                Dim dsContacts As New DataSet
                Try
                    oCmd.CommandText = "select contact,emergency,guardian,hphone,wphone from contacts where client_key = " & openclikey.ToString.Trim & " order by emergency, guardian desc"
                    daContacts.SelectCommand = oCmd
                    daContacts.Fill(dsContacts, "Contacts")
                Catch ex As Exception
                    MsgBox("Error: Unable to access Contacts for client=" & openclikey.ToString.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
                End Try
                'If planandcontact Then
                Dim PlanRow As DataRow
                '            Dim rawdate As Date
                Dim fixdate As String
                If dsPlans.Tables("Plans").Rows.Count > 0 Then
                    For Each PlanRow In dsPlans.Tables("Plans").Rows
                        'rawdate = PlanRow("effective").Todate
                        fixdate = PlanRow("effective").ToString.Trim
                    Next
                Else
                    fixdate = ""
                End If
                namewind = namewind & "<large><b>Current " & ReferToPlan.Trim & " Date: </b>" & fixdate & "</large><br>"
                If dsContacts.Tables("Contacts").Rows.Count > 0 Then
                    Dim ContactRow As DataRow
                    Dim sayit As String
                    For Each ContactRow In dsContacts.Tables("Contacts").Rows
                        Dim guard As Boolean
                        guard = ContactRow("guardian")
                        If ContactRow("guardian") And ContactRow("emergency") And ClientAge >= 18 Then
                            sayit = "Conservator, Emergency Contact:"
                        ElseIf ContactRow("guardian") And ClientAge >= 18 Then
                            sayit = "Conservator:"
                        ElseIf ContactRow("guardian") And ContactRow("emergency") And ClientAge < 18 Then
                            sayit = "Guardian, Emergency Contact:"
                        ElseIf ContactRow("guardian") And ClientAge < 18 Then
                            sayit = "Guardian:"
                        ElseIf ContactRow("emergency") Then
                            sayit = "Emergency Contact:"
                        Else
                            sayit = "Contact:"
                        End If
                        namewind = namewind & "<large><b>" & sayit & " </b><br>" & ContactRow("contact").ToString.Trim & "</large><br>"
                        namewind = namewind & "<large><b>Home: </b>" & ContactRow("hphone").ToString.Trim & "&nbsp&nbsp<br><b>Work: </b>" & ContactRow("wphone").ToString.Trim & "</large><br>"
                    Next
                End If
                namewind = namewind & "<large><b>Medical Alerts: </b>" & CliInfoRow("medalert").ToString.Trim & "</large><br>"
                namewind = namewind & "</p></body></html>"
                'Dim doc As mshtml.HTMLDocument
                WebBrowser2.Navigate("about::blank")
                Me.WebBrowser2.DocumentText = namewind
                'doc = DirectCast(Me.WebBrowser1.Document, mshtml.HTMLDocument)
                'doc.Script.document.clear()
                'doc.Script.document.write(namewind)
                'doc.Script.document.close()
                dropconn(oConnection)

            End If
        End Sub


        Private Sub GenericMenuClickHandler(ByVal sender As Object, ByVal e As System.EventArgs)

        End Sub
        Private Sub GenericMenuPopupHandler(ByVal sender As Object, ByVal e As System.EventArgs)

        End Sub
        Private Sub GenericMenuSelectHandler(ByVal sender As Object, ByVal e As System.EventArgs)

        End Sub
        Private Sub MainMenu1_Layout(ByVal sender As Object, ByVal e As System.Windows.Forms.LayoutEventArgs) Handles MyBase.Layout
            If Me.InChild Then
                If Not Me.MouseIsDown Then
                    'Me.MyChild.Layout()
                End If
            End If
        End Sub


        Protected Sub MenuSelect(ByVal sender As Object, ByVal e As System.EventArgs)
            MessageBox.Show("Picked menu item " & sender.Parent.Text & " - " & sender.Text, "Picked menu item " & sender.Text & " - " & sender.Parent.Text)
            If sender.Parent.Text = "&Documentation" And sender.Text = "&Open" Then
                'Dim x As ObjectiveDataGrid = New ObjectiveDataGrid
                'x.FormBorderStyle = FormBorderStyle.None
                'Me.AddOwnedForm(x)
                'Dim lResult As Long
                'Me.PictureBox1.Visible = False
                'x.origHeight = x.ClientSize.Height
                'x.origWidth = x.ClientSize.Width
                'x.MdiParent = Me
                'x.WindowState = FormWindowState.Maximized
                'x.Show()
                'Me.MyChild = x
                'Me.InChild = 1
            End If
        End Sub

        Private Shadows Sub MouseDown(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)
            Me.MouseIsDown = 1
            MouseDown(sender, ne)
        End Sub

        Private Shadows Sub MouseUp(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)
            Me.MouseIsDown = 0
            MouseUp(sender, ne)
        End Sub
        Friend WithEvents PictureBox1 As System.Windows.Forms.PictureBox
        Private Sub distroy()
            Me.Close()
        End Sub
        Private Sub RevealIP()
            Dim ipad As String = ""
            Dim holdhelp As String = helpvect
            helpvect = "INETADDY"
            Dim whynots As String = ""

            'declare integer RegQueryValueEx in Win32API as RegQueryString integer nHKey, string lpszValueName, integer dwReserved, integer @lpdwType, string @lpbData, integer @lpcbData
            'Dim subkey As String = "Software\\Microsoft\\Microsoft SQL Server\\PPServer\\MSSQLServer\\SuperSocketNetLib\\Tcp"
            Dim subkey As String = "Software\\Microsoft\\Microsoft SQL Server\\YOUKON\\MSSQLServer\\SuperSocketNetLib\\Tcp"
            Dim masterkey As Integer = HKEY_LOCAL_MACHINE

            Dim regVersion As RegistryKey
            regVersion = Registry.LocalMachine.OpenSubKey(subkey, False)
            Dim myPort As String = ""
            If (Not regVersion Is Nothing) Then
                myPort = regVersion.GetValue("TcpPort", 0)
                regVersion.Close()
            End If
            ipad = ""
            If "" <> myPort And "" <> ipad Then
                MsgBox("To log in to this server via the Internet, use this address as your server name:" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + "                                              " + ipad + "," + myPort, MsgBoxStyle.OkOnly)
            Else
                Dim myProcessOutPut As String = ""
                Dim myProcess As New Process
                Dim myProcessStartInfo As New ProcessStartInfo("IPCONFIG.exe")
                myProcessStartInfo.UseShellExecute = False
                myProcessStartInfo.RedirectStandardOutput = True
                myProcess.StartInfo = myProcessStartInfo
                myProcess.Start()
                myProcessOutPut = myProcess.StandardOutput.ReadToEnd
                Dim myIP As String = myProcessOutPut.Substring(myProcessOutPut.IndexOf(":", myProcessOutPut.IndexOf("IP Address") + 2), 15)
                myIP.Replace(Chr(13), "")
                myIP.Replace(Chr(10), "")
                myIP = myIP.Trim
                If myIP <> "" Then
                    ipad = myIP
                    If "" <> myPort Then
                        MsgBox("To log in to this server via the Internet, use this address as your server name:" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + "                                              " + ipad + "," + myPort, MsgBoxStyle.OkOnly)
                    Else
                        MsgBox("Your IP Address is " + ipad + Chr(13) + Chr(10) + "Unable to determine port at which server is accessible from the Internet" + Chr(13) + Chr(10) + whynots, MsgBoxStyle.OkOnly)
                    End If
                Else
                    If "" <> myPort Then
                        MsgBox("Your Port Number is " + myPort + Chr(13) + Chr(10) + "Unable to determine IP address at which server is accessible from the Internet" + Chr(13) + Chr(10) + whynots, MsgBoxStyle.OkOnly)
                    Else
                        MsgBox("Unable to determine address at which server is accessible from the Internet" + Chr(13) + Chr(10) + whynots, MsgBoxStyle.OkOnly)
                    End If
                End If
            End If

        End Sub
        Private Sub LogInProc()
            Dim isoStore As IsolatedStorageFile
            isoStore = IsolatedStorageFile.GetStore(IsolatedStorageScope.User Or IsolatedStorageScope.Assembly Or IsolatedStorageScope.Domain Or IsolatedStorageScope.Roaming, Nothing, Nothing)
            Dim filenames As String()
            Dim file As String

            filenames = isoStore.GetFileNames("odbcservername")
            For Each file In filenames
                Dim reader As New StreamReader(New IsolatedStorageFileStream("odbcservername", FileMode.Open, isoStore))
                odbcservername = reader.ReadLine
                reader.Close()
            Next
            filenames = isoStore.GetFileNames("odbcdatabase")
            For Each file In filenames
                Dim reader As New StreamReader(New IsolatedStorageFileStream("odbcdatabase", FileMode.Open, isoStore))
                odbcdatabase = reader.ReadLine
                reader.Close()
            Next
            filenames = isoStore.GetFileNames("odbcusername")
            For Each file In filenames
                Dim reader As New StreamReader(New IsolatedStorageFileStream("odbcusername", FileMode.Open, isoStore))
                odbcusername = reader.ReadLine
                reader.Close()
            Next
            Dim sysinfoquery As String
            Dim daSysInfo As OdbcDataAdapter
            Dim dsSysInfo As New DataSet
            Dim SysInfoRow As DataRow
            'Dim LoginForm As New PPSmain.ODBCLogInForm
            'create a new cusbehavior
            Dim LogInClass As New PPSmain.cusBehaviorODBCLogIn
            LogInClass.ActionOnODBCLogInForm_Load()
            Dim Retval As DialogResult

            If (Retval = DialogResult.OK) Then 'If Not (Retval = DialogResult.OK) Then
                bailpps = True
                'Me.Close()
                Exit Sub
                'Application.Exit()
            Else
                'strconn = "Driver={SQL Server};Server=" & odbcservername & ";DATABASE=" & odbcdatabase & ";UID=" & odbcusername & ";PWD=" & loginpass

                Dim writer As New StreamWriter(New IsolatedStorageFileStream("odbcservername", FileMode.Create, isoStore))
                writer.WriteLine(odbcservername)
                writer.Close()
                Dim writer2 As New StreamWriter(New IsolatedStorageFileStream("odbcdatabase", FileMode.Create, isoStore))
                writer2.WriteLine(odbcdatabase)
                writer2.Close()
                Dim writer3 As New StreamWriter(New IsolatedStorageFileStream("odbcusername", FileMode.Create, isoStore))
                writer3.WriteLine(odbcusername)
                writer3.Close()
                LoadArrays()
                If GoDirectlyToJail Then
                    bailpps = True
                    'Application.Exit()
                    'Me.Close()
                    Exit Sub
                Else
                    Dim cn As New OdbcConnection(strconn)
                    sysinfoquery = "SELECT noclient, altcliname, providernm, progplannm, xcasemannm, trainname, servoname, goalsnm, objname, stepname, reviewernm, inactivity, careplantitle FROM SYSINFO"
                    ' 0. noclient, 
                    ' 1. altcliname, 
                    ' 2. providernm, 
                    ' 3. progplannm, 
                    ' 4. xcasemannm, 
                    ' 5. trainname, 
                    ' 6. servoname, 
                    ' 7. goalsnm, 
                    ' 8. objname, 
                    ' 9. stepname, 
                    '10. reviewernm, 
                    '11. inactivity, 
                    '12. careplantitle 
                    daSysInfo = New OdbcDataAdapter(sysinfoquery, cn)
                    daSysInfo.Fill(dsSysInfo, "SysInfo")
                    If dsSysInfo.Tables("SysInfo").Rows.Count > 0 Then
                        'For Each SysInfoRow In dsSysInfo.Tables("SysInfo").Rows  'datarow("FIELD").tostring
                        'ReferToCli = IIf(SysInfoRow("noclient").ToString.Trim, IIf("" = SysInfoRow("altcliname").ToString.Trim, "Person", SysInfoRow("altcliname").ToString.Trim), "Client")
                        ReferToCli = IIf(dsSysInfo.Tables("SysInfo").Rows(0)(0).ToString.Trim, IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(1).ToString.Trim, "Person", dsSysInfo.Tables("SysInfo").Rows(0)(1).ToString.Trim), "Client")
                        'ReferToCliS = IIf("" = SysInfoRow("altcliname").ToString.Trim, "People", mkplural(ReferToCli))
                        'ReferToProv = IIf("" = SysInfoRow("providernm").ToString.Trim, "Service Provider", SysInfoRow("providernm").ToString.Trim)
                        'ReferToPlan = IIf("" = SysInfoRow("progplannm").ToString.Trim, "ISP", SysInfoRow("progplannm").ToString.Trim)
                        'xCaseMan = IIf("" = SysInfoRow("xcasemannm").ToString.Trim, "External Case Manager", SysInfoRow("xcasemannm").ToString.Trim)
                        'ReferToTrain = IIf("" = SysInfoRow("trainname").ToString.Trim, "Training Objective", SysInfoRow("trainname").ToString.Trim)
                        'ReferToServ = IIf("" = SysInfoRow("servoname").ToString.Trim, "Service Objective", SysInfoRow("servoname").ToString.Trim)
                        'ReferToGoal = IIf("" = SysInfoRow("goalsnm").ToString.Trim, "Personal Goal", SysInfoRow("goalsnm").ToString.Trim)

                        ReferToCliS = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(1).ToString.Trim, "People", mkplural(ReferToCli))
                        ReferToProv = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(2).ToString.Trim, "Service Provider", dsSysInfo.Tables("SysInfo").Rows(0)(2).ToString.Trim)
                        ReferToPlan = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(3).ToString.Trim, "ISP", dsSysInfo.Tables("SysInfo").Rows(0)(3).ToString.Trim)
                        xCaseMan = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(4).ToString.Trim, "External Case Manager", dsSysInfo.Tables("SysInfo").Rows(0)(4).ToString.Trim)
                        ReferToTrain = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(5).ToString.Trim, "Training Objective", dsSysInfo.Tables("SysInfo").Rows(0)(5).ToString.Trim)
                        ReferToServ = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(6).ToString.Trim, "Service Objective", dsSysInfo.Tables("SysInfo").Rows(0)(6).ToString.Trim)
                        ReferToGoal = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(7).ToString.Trim, "Personal Goal", dsSysInfo.Tables("SysInfo").Rows(0)(7).ToString.Trim)

                        'If upper(Right(Trim(refertogoal), 1)) = "S" And Not upper(Right(Trim(refertogoal), 2)) = "SS" Then
                        If ReferToGoal.ToUpper.Trim.Substring(ReferToGoal.Trim.Length - 1, 1) = "S" And Not ReferToGoal.ToUpper.Trim.Substring(ReferToGoal.Trim.Length - 2, 2) = "SS" Then
                            'refertogoal = subs(Trim(refertogoal), 1, Len(Trim(refertogoal)) - 1)
                            ReferToGoal = ReferToGoal.Trim.Substring(1, ReferToGoal.Trim.Length - 1)
                        End If
                        'ReferToObj = IIf("" = SysInfoRow("objname").ToString.Trim, "Objective", SysInfoRow("objname").ToString.Trim)
                        'ReferToStep = IIf("" = SysInfoRow("stepname").ToString.Trim, "  Step", SysInfoRow("stepname").ToString.Trim)
                        'ReferToQMRP = IIf("" = SysInfoRow("reviewernm").ToString.Trim, "QMRP", SysInfoRow("reviewernm").ToString.Trim)
                        'timeoutintervalinseconds = (SysInfoRow("inactivity") * 60) - 6
                        'ReferToCP = IIf("" = SysInfoRow("careplantitle").ToString.Trim, "Nursing Care Plan", SysInfoRow("careplantitle").ToString.Trim)
                        ReferToObj = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(8).ToString.Trim, "Objective", dsSysInfo.Tables("SysInfo").Rows(0)(8).ToString.Trim)
                        ReferToStep = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(9).ToString.Trim, "  Step", dsSysInfo.Tables("SysInfo").Rows(0)(9).ToString.Trim)
                        ReferToQMRP = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(10).ToString.Trim, "QMRP", dsSysInfo.Tables("SysInfo").Rows(0)(10).ToString.Trim)
                        timeoutintervalinseconds = (dsSysInfo.Tables("SysInfo").Rows(0)(11) * 60) - 6
                        ReferToCP = IIf("" = dsSysInfo.Tables("SysInfo").Rows(0)(12).ToString.Trim, "Nursing Care Plan", dsSysInfo.Tables("SysInfo").Rows(0)(12).ToString.Trim)
                        'Next
                    End If
                    Me.Visible = False
                    RefreshMainMenu3()
                    Me.Visible = True

                End If
            End If
            If openclikey = 0 Then
                Me.PictureBox2.Visible = False
                Me.WebBrowser1.Visible = False
                Me.WebBrowser2.Visible = False
                Me.Label1.Visible = True
                Me.Label2.Visible = True
                Me.Label3.Visible = True
                Me.Label4.Text = "Copyright 1998-2005 by Habilitation Software, Inc."
                Me.Label4.Visible = True
                Me.Label5.Text = "Using database " + odbcdatabase.Trim + " on server " + odbcservername.Trim
                Me.Label5.Visible = True
                If userfirst = Nothing Then
                    Me.label16.Text = "Welcome to PPS"
                Else
                    Me.Label6.Text = "Welcome to PPS, " + userfirst.Trim + " " + userlast.Trim + "!"
                End If
                Me.Label6.Visible = True
                'If Not "sa" = odbcusername.Trim.ToLower Then
                If Not "system" = odbcusername.Trim.ToLower Then
                    GetStats()
                    Me.label10.Visible = True
                    Me.label11.Visible = True
                    Me.label12.Visible = True
                    Me.label13.Visible = True
                    Me.label14.Visible = True
                    Me.label15.Visible = True
                    Me.label16.Visible = True
                    Me.label17.Visible = True
                    Me.label20.Visible = True
                    Me.label21.Visible = True
                    Me.label22.Visible = True
                    Me.label23.Visible = True
                    Me.label24.Visible = True
                    Me.label25.Visible = True
                    Me.label26.Visible = True
                    Me.label27.Visible = True
                End If
            Else
                Me.BackgroundImage = Nothing
                Dim MenuHigh As Integer = SystemInformation.MenuHeight
                Dim widthDiff As Integer = (Me.Width - Me.ClientRectangle.Width)
                Dim heightDiff As Integer = (Me.Height - Me.ClientRectangle.Height)
                Dim borderSize As Integer = widthDiff \ 2
                Dim heightTitleBar As Integer = heightDiff - borderSize
                drawcliwind()
                Me.PictureBox2.Visible = True
                Me.WebBrowser1.Visible = True
                Me.WebBrowser2.Visible = True
                Me.Label1.Visible = False
                Me.Label2.Visible = False
                Me.Label3.Visible = False
                Me.Label4.Visible = False
                Me.Label5.Visible = False
                Me.Label6.Visible = False
                Me.label10.Visible = False
                Me.label11.Visible = False
                Me.label12.Visible = False
                Me.label13.Visible = False
                Me.label14.Visible = False
                Me.label15.Visible = False
                Me.label16.Visible = False
                Me.label17.Visible = False
                Me.label20.Visible = False
                Me.label21.Visible = False
                Me.label22.Visible = False
                Me.label23.Visible = False
                Me.label24.Visible = False
                Me.label25.Visible = False
                Me.label26.Visible = False
                Me.label27.Visible = False
            End If

        End Sub
        Private Sub HideMainFormControls()
            Me.PictureBox2.Visible = False
            Me.WebBrowser1.Visible = False
            Me.WebBrowser2.Visible = False
            Me.Label1.Visible = False
            Me.Label2.Visible = False
            Me.Label3.Visible = False
            Me.Label4.Visible = False
            Me.Label5.Visible = False
            Me.Label6.Visible = False
            Me.label10.Visible = False
            Me.label11.Visible = False
            Me.label12.Visible = False
            Me.label13.Visible = False
            Me.label14.Visible = False
            Me.label15.Visible = False
            Me.label16.Visible = False
            Me.label17.Visible = False
            Me.label20.Visible = False
            Me.label21.Visible = False
            Me.label22.Visible = False
            Me.label23.Visible = False
            Me.label24.Visible = False
            Me.label25.Visible = False
            Me.label26.Visible = False
            Me.label27.Visible = False

        End Sub
        '    Private Sub ReLogIn()
        '        loginpass = ""
        '        If ppsexeparams < 2 Then
        '            odbcusername = ""
        '        End If
        '        openfirst = ""
        '        openmiddle = ""
        '        openlast = ""
        '        openclino = ""
        '        openclikey = -1
        '        openobjnam = ""
        '        openobjno = ""
        '        openobjkey = -1
        '        openpicture = ""
        '        If Type("dacliwind") = "O" Then
        '            If .not.isnull(dacliwind) Then
        '                dacliwind.release()
        '            End If
        '            dacliwind = ""
        '        End If
        '*if timeoutintervalinseconds>0
        '        If Type("_screen.Autologoff") <> "U" Then
        '  _screen.autologoff.enabled=.f.
        '        End If
        '*endif
        '        _SCREEN.Caption = "The Personal Planning System"
        'do form odbclogin
        '            If bailedpps Then
        '                If gothelp Then
        '    HH_CLOSE_ALL = 18 && &H12
        '                    HtmlHelp(0, "", HH_CLOSE_ALL, 0)
        '                End If
        '  on shutdown
        '                quit()
        '            End If
        '*if timeoutintervalinseconds>0
        '            If Type("_screen.Autologoff") <> "U" Then
        '  _screen.autologoff.enabled=.t.
        '            End If
        '*endif
        'public tableinfo[200,6]
        '            For z = 1 To 200
        '  tableinfo[z,1]=tablenames[z]
        '  tableinfo[z,2]=tablekeys[z]
        '  tableinfo[z,3]=.f.
        '  tableinfo[z,4]=.f.
        '  tableinfo[z,5]=.f.
        '  tableinfo[z,6]=.f.
        '            Next
        'declare tableright[1,5]
        'tableright[1,1]="ZZZZ"
        'do getconn
        '                oAmSysAdmin = oConnection.Execute("SELECT PERMISSIONS() AS PERMCODE")
        '                userissysadmin = bitand(2, oAmSysAdmin.fields("PERMCODE").value) = 2
        'do refreshrightsray in pps
        'if 'learn'==subs(lower(odbcdatabase),1,5)  and  .not. lower(trim(odbcdatabase))=="learnmaster"  and  trim(odbcusername)=='sa'
        '                        If timedmessage("Restore " + Trim(odbcdatabase) + " to starting point?", 292) = 6 Then
        '    do restoretostartingpoint
        '  else
        '    do timewarp with "Ask"
        '  endif
        '                    End If
        'do rebuildallstaff in pps
        'do rebuildallclient in pps
        'do rebuildallclient2 in pps
        'do rebuildallassess in pps
        'DO rebuildalllivunit in pps
        'do rebuildpicklists in pps
        'do reaxis in pps
        'nodupobjno=.t.
        'holderr=on("ERROR")
        'on error nodupobjno=.f.
        '                                                oNodup = oConnection.Execute("select nodupobj from sysinfo")
        'if nodupobjno=.t.
        '                                                    nodupobjno = oNodup.fields("nodupobj").value
        '                                                    oNodup.close()
        '                                                End If
        '                                                oNodup = ""
        '                                                release(oNodup)
        '                                                have_field = oConnection.Execute("SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE lower(INFORMATION_SCHEMA.COLUMNS.COLUMN_NAME)='usecensus' AND lower(INFORMATION_SCHEMA.COLUMNS.TABLE_NAME)='sysinfo'")
        '                                                If Not have_field.eof() Then
        '                                                    oUsecensus = oConnection.Execute("select usecensus from sysinfo")
        '                                                    usecensus = oUsecensus.fields("usecensus").value
        '                                                End If
        '                                                have_field = ""
        '                                                oUsecensus = ""
        'on error &holderr
        'on error gaff=.f.
        '                                                oAgency = oConnection.Execute("select usecriteri from sysinfo")
        '                                                usecriteria = oAgency.fields("usecriteri").value
        '                                                oAgency.Close()
        '                                                oAgency = ""
        '                                                release(oAgency)
        'on error &holderr
        '                                                setepoch()
        'do sa_patches in pps
        '*!*	oConnection.Close
        '*!*	oConnection=""
        '*!*	release oConnection
        'do dropconn
        '                                                        If openclikey > 0 Then
        '  _SCREEN.Caption="The Personal Planning System - "+trim(odbcdatabase)+": "+trim(openfirst)+trim(' '+openmiddle)+' '+trim(openlast)
        '                                                        Else
        '                                                            _SCREEN.Caption = "The Personal Planning System - " + Trim(odbcdatabase)
        '                                                        End If
        '=defmenu()
        '*!*	if "State of California"$thisagency .or. "Lanterman"$thisagency
        '*!*	  do rebuild_tsi
        '*!*	endif

        '    End Sub
        'Private Sub Form1_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.Activated
        '    If bailpps Then
        '        'Me.Close()
        '    End If
        'End Sub
        Public Sub ShowMainBackground(ByRef param As Boolean)
            If Not openclikey > 0 Then
                If param Then
                    Me.BackgroundImage = PPSmain.My.Resources.sqlrock
                Else
                    Me.BackgroundImage = Nothing
                End If
                Me.Label1.Visible = param
                Me.Label2.Visible = param
                Me.Label3.Visible = param
                Me.Label4.Visible = param
                Me.Label5.Visible = param
                Me.Label6.Visible = param
                Me.label10.Visible = param
                Me.label11.Visible = param
                Me.label12.Visible = param
                Me.label13.Visible = param
                Me.label14.Visible = param
                Me.label15.Visible = param
                Me.label16.Visible = param
                Me.label17.Visible = param
                Me.label20.Visible = param
                Me.label21.Visible = param
                Me.label22.Visible = param
                Me.label23.Visible = param
                Me.label24.Visible = param
                Me.label25.Visible = param
                Me.label26.Visible = param
                Me.label27.Visible = param
            End If
        End Sub
    End Class

    'Private Sub RefreshMainMenu()
    '    MainMenu1.MenuItems.Clear()
    '    Dim topmenuquery, submenuquery, repeatquery, subsubmenuquery As String
    '    Dim strconn As String
    '    Dim rsTopmenu, rsSubmenu, rsRepeat, rsSubSubMenu As OdbcDataAdapter
    '    Dim dsrepeat As New DataSet
    '    Dim dssub As New DataSet
    '    Dim ds As New DataSet
    '    Dim rowTop, rowSub, rowRepeat, rowSubSub As DataRow
    '    Dim dex, subdex, subsubdex As Integer
    '    'Dim topmenuquery As String
    '    strconn = "Driver={SQL Server};Server=" & odbcservername & ";DATABASE=" & odbcdatabase & ";UID=" & odbcusername & ";PWD=" & loginpass
    '    Dim cn As New OdbcConnection(strconn)
    '    If openclikey > 0 Then
    '        topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0 AND OPENCHART=1"
    '    Else
    '        topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0 AND CLOSEDCHART=1"
    '    End If
    '    'topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0"
    '    rsTopmenu = New OdbcDataAdapter(topmenuquery, cn)
    '    rsTopmenu.Fill(ds, "PPSMenu")
    '    Dim topMenuRay(ds.Tables("PPSMenu").Rows.Count) As MenuItem
    '    dex = 0
    '    Dim subMenuRay(1) As MenuItem
    '    For Each rowTop In ds.Tables("PPSMenu").Rows
    '        If openclikey > 0 Then
    '            submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE OPENCHART=1 AND PARENT_KEY=" & rowTop("MENU_KEY").ToString
    '        Else
    '            submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE CLOSEDCHART=1 AND PARENT_KEY=" & rowTop("MENU_KEY").ToString
    '        End If
    '        'submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=" & rowTop("MENU_KEY").ToString
    '        rsSubmenu = New OdbcDataAdapter(submenuquery, cn)
    '        rsSubmenu.Fill(dssub, "PPSMenu2")
    '        ReDim subMenuRay(dssub.Tables("PPSMenu2").Rows.Count)
    '        subdex = 0
    '        topMenuRay(dex) = New MenuItem(rowTop("MENUNAME").Trim, New System.EventHandler(AddressOf GenericMenuHandler))
    '        For Each rowSub In dssub.Tables("PPSMenu2").Rows
    '            If rowSub("REPEATS") = True Then
    '                repeatquery = rowSub("REPEATQUERY").ToString
    '                If repeatquery.Trim.EndsWith("CLIENT_KEY=-999") Then
    '                    repeatquery = repeatquery.Replace("CLIENT_KEY=-999", "CLIENT_KEY=" & openclikey.ToString.Trim)
    '                End If
    '                'submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=" & rowTop("MENU_KEY").ToString
    '                rsRepeat = New OdbcDataAdapter(repeatquery, cn)
    '                rsRepeat.Fill(dsrepeat, "Repeat")
    '                ReDim subMenuRay(subMenuRay.Length + dsrepeat.Tables("Repeat").Rows.Count - 1)
    '                For Each rowRepeat In dsrepeat.Tables("Repeat").Rows
    '                    subMenuRay(subdex) = New MenuItem(rowRepeat(0).Trim, New System.EventHandler(AddressOf GenericMenuHandler))
    '                    topMenuRay(dex).MenuItems.Add(subMenuRay(subdex))
    '                    subdex = subdex + 1
    '                Next
    '            Else
    '                subMenuRay(subdex) = New MenuItem(rowSub("MENUNAME").Trim, New System.EventHandler(AddressOf GenericMenuHandler))
    '                topMenuRay(dex).MenuItems.Add(subMenuRay(subdex))
    '                subdex = subdex + 1
    '            End If
    '        Next
    '        Me.MainMenu1.MenuItems.Add(topMenuRay(dex))
    '        rsSubmenu.Dispose()
    '        dssub.Clear()
    '        dex = dex + 1
    '    Next

    'End Sub
    'Private Sub RefreshMainMenu2()
    '    MainMenu1.MenuItems.Clear()
    '    Dim menuquery(1), repeatquery As String
    '    Dim strconn As String
    '    Dim rsTopmenu, rsSubmenu, rsRepeat, rsSubSubMenu As OdbcDataAdapter
    '    Dim dastack(1) As OdbcDataAdapter
    '    Dim dsstack(1) As DataSet

    '    Dim dsrepeat As New DataSet
    '    Dim dssub As New DataSet
    '    Dim ds As New DataSet
    '    Dim rowStack(1), rowRepeat(1), rowWork As DataRow
    '    Dim dex(1), stackdepth As Integer
    '    Dim MenuStack(1) As MenuItem
    '    'Dim topmenuquery As String
    '    strconn = "Driver={SQL Server};Server=" & odbcservername & ";DATABASE=" & odbcdatabase & ";UID=" & odbcusername & ";PWD=" & loginpass
    '    Dim cn As New OdbcConnection(strconn)
    '    If openclikey > 0 Then
    '        menuquery(0) = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0 AND OPENCHART=1"
    '    Else
    '        menuquery(0) = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0 AND CLOSEDCHART=1"
    '    End If
    '    'topmenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=0"
    '    rsTopmenu = New OdbcDataAdapter(menuquery(0), cn)
    '    rsTopmenu.Fill(ds, "PPSMenu")
    '    dsstack(0) = ds
    '    Dim workmenu As MenuItem
    '    'caj Dim topMenuRay(ds.Tables("PPSMenu").Rows.Count) As MenuItem
    '    Dim topMenuRay(dsstack(0).Tables("PPSMenu").Rows.Count) As MenuItem
    '    dex(0) = 0
    '    Dim subMenuRay(1, 1) As Array
    '    Dim iterations As Integer
    '    iterations = 0
    '    While dex(0) < dsstack(0).Tables(0).Rows.Count And iterations < 1000
    '        'Put Current Item On Menu
    '        rowWork = rowStack(stackdepth)
    '        If rowWork("REPEATS") = True Then
    '            repeatquery = rowWork("REPEATQUERY").ToString
    '            If repeatquery.Trim.EndsWith("CLIENT_KEY=-999") Then
    '                repeatquery = repeatquery.Replace("CLIENT_KEY=-999", "CLIENT_KEY=" & openclikey.ToString.Trim)
    '            End If
    '            'submenuquery = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE PARENT_KEY=" & rowTop("MENU_KEY").ToString
    '            rsRepeat = New OdbcDataAdapter(repeatquery, cn)
    '            rsRepeat.Fill(dsrepeat, "Repeat")
    '            ReDim subMenuRay(stackdepth, subMenuRay.Length + dsrepeat.Tables("Repeat").Rows.Count - 1)
    '            For Each rowRepeat In dsrepeat.Tables("Repeat").Rows
    '                Dim workitem As MenuItem

    '                workitem = New MenuItem(rowRepeat(0).ToString.Trim, New System.EventHandler(AddressOf GenericMenuHandler))
    '                If stackdepth = 0 Then
    '                    Me.MainMenu1.MenuItems.Add(workitem)
    '                    MenuStack(stackdepth) = workitem
    '                Else
    '                    Dim workparent As MenuItem
    '                    workparent = MenuStack(stackdepth - 1)
    '                    workparent.MenuItems.Add(workitem)
    '                End If
    '                MenuStack(stackdepth) = workitem
    '                iterations = iterations + 1
    '                ReDim Preserve Me.ShadowMenuArray(iterations, 3)
    '                Me.ShadowMenuArray(iterations, 1) = workitem.Handle
    '                Me.ShadowMenuArray(iterations, 2) = rowWork("FORM_NAME").Trim
    '                Me.ShadowMenuArray(iterations, 3) = rowRepeat(0).ToString.Trim
    '            Next
    '        Else
    '            Dim workitem As MenuItem
    '            workitem = New MenuItem(rowWork("MENUNAME").Trim, New System.EventHandler(AddressOf GenericMenuHandler))
    '            If stackdepth = 0 Then
    '                Me.MainMenu1.MenuItems.Add(workitem)
    '                MenuStack(stackdepth) = workitem
    '            Else
    '                Dim workparent As MenuItem
    '                workparent = MenuStack(stackdepth - 1)
    '                workparent.MenuItems.Add(workitem)
    '            End If
    '            MenuStack(stackdepth) = workitem
    '            iterations = iterations + 1
    '        End If

    '        'Try to descend one level
    '        stackdepth = stackdepth + 1
    '        ReDim menuquery(stackdepth)
    '        If openclikey > 0 Then
    '            menuquery(stackdepth) = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE OPENCHART=1 AND PARENT_KEY=" & rowWork("MENU_KEY").ToString
    '        Else
    '            menuquery(stackdepth) = "SELECT MENUNAME, MENU_KEY, PARENT_KEY, REPEATS, REPEATQUERY, FORM_NAME, FORM_PARAM, SHORTCUT FROM PPSMENU WHERE CLOSEDCHART=1 AND PARENT_KEY=" & rowWork("MENU_KEY").ToString
    '        End If
    '        ReDim dastack(stackdepth)
    '        ReDim dsstack(stackdepth)
    '        dastack(stackdepth) = New OdbcDataAdapter(menuquery(stackdepth), cn)
    '        dsstack(stackdepth) = New DataSet
    '        rsTopmenu.Fill(dsstack(stackdepth), "PPSMenu" & stackdepth.ToString.Trim)
    '        If dsstack(stackdepth).Tables(0).Rows.Count > 0 Then
    '            ReDim rowStack(stackdepth)
    '            ReDim dex(stackdepth)
    '            dex(stackdepth) = 0
    '            rowStack(stackdepth) = dsstack(stackdepth).Tables(0).Rows(dex(stackdepth))
    '        Else
    '            'Try to find next sibling at current level
    '            stackdepth = stackdepth - 1
    '            If stackdepth < 0 Then
    '                Exit While
    '            End If
    '            dex(stackdepth) = dex(stackdepth) + 1
    '            If dex(stackdepth) < dsstack(stackdepth).Tables(0).Rows.Count Then
    '                rowStack(stackdepth) = dsstack(stackdepth).Tables(0).Rows(dex(stackdepth))
    '            Else
    '                'Try to find lowest level that has a next sibling
    '                Dim z As Integer
    '                For z = stackdepth To 0 Step -1
    '                    stackdepth = stackdepth - 1
    '                    dex(stackdepth) = dex(stackdepth) + 1
    '                    If dex(stackdepth) < dsstack(stackdepth).Tables(0).Rows.Count Then
    '                        rowStack(stackdepth) = dsstack(stackdepth).Tables(0).Rows(dex(stackdepth))
    '                        Exit For
    '                    End If
    '                Next
    '            End If
    '        End If
    '    End While
    'End Sub
End Namespace
