Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class AssessLib
    'Inherits gForm.gForm
    Public origHeight As Integer
    Public origWidth As Integer
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents g3Cancel As System.Windows.Forms.Button
    Friend WithEvents g3OK As System.Windows.Forms.Button
    Friend WithEvents g3Delete As System.Windows.Forms.Button
    Friend WithEvents g3Edit As System.Windows.Forms.Button
    Friend WithEvents g3Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid3 As System.Windows.Forms.DataGrid
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Text4 As HTextBox
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Text5 As HTextBox
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents CheckBox1 As System.Windows.Forms.CheckBox
    Friend WithEvents g4Cancel As System.Windows.Forms.Button
    Friend WithEvents g4OK As System.Windows.Forms.Button
    Friend WithEvents g4Delete As System.Windows.Forms.Button
    Friend WithEvents g4Edit As System.Windows.Forms.Button
    Friend WithEvents g4Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid4 As System.Windows.Forms.DataGrid
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend WithEvents NumericUpDown2 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents NumericUpDown1 As System.Windows.Forms.NumericUpDown
    Friend WithEvents NumericUpDown3 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents NumericUpDown4 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents CheckBox2 As System.Windows.Forms.CheckBox
    Friend WithEvents g5Cancel As System.Windows.Forms.Button
    Friend WithEvents g5OK As System.Windows.Forms.Button
    Friend WithEvents g5Delete As System.Windows.Forms.Button
    Friend WithEvents g5Edit As System.Windows.Forms.Button
    Friend WithEvents g5Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid5 As System.Windows.Forms.DataGrid
    Friend WithEvents NumericUpDown5 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents NumericUpDown6 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents CheckBox3 As System.Windows.Forms.CheckBox
    Friend WithEvents g6Cancel As System.Windows.Forms.Button
    Friend WithEvents g6OK As System.Windows.Forms.Button
    Friend WithEvents g6Delete As System.Windows.Forms.Button
    Friend WithEvents g6Edit As System.Windows.Forms.Button
    Friend WithEvents g6Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid6 As System.Windows.Forms.DataGrid
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Label12 As System.Windows.Forms.Label
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Text2 As HTextBox
    Friend WithEvents Text3 As HTextBox
    Friend WithEvents g2Custom As System.Windows.Forms.Button
    Friend WithEvents g2Options As System.Windows.Forms.Button
    Friend WithEvents g3Custom As System.Windows.Forms.Button
    Friend WithEvents g3Options As System.Windows.Forms.Button
    Friend WithEvents g4Done As System.Windows.Forms.Button
    Friend WithEvents g4Custom As System.Windows.Forms.Button
    Friend WithEvents g4Options As System.Windows.Forms.Button
    Friend WithEvents g5Done As System.Windows.Forms.Button
    Friend WithEvents g5Custom As System.Windows.Forms.Button
    Friend WithEvents g5Options As System.Windows.Forms.Button
    Friend WithEvents g6Done As System.Windows.Forms.Button
    Friend WithEvents g6Custom As System.Windows.Forms.Button
    Friend WithEvents g6Options As System.Windows.Forms.Button

    Public AssessmentsInsertCmd, AssessmentsUpdateCommand, AssessmentsDeleteCommand, SectionInsertCommand, SectionUpdateCommand, SectionDeleteCommand As OdbcCommand
    Public daAssessments As New OdbcDataAdapter
    Public dsAssessments As New DataSet
    Public daSection As New OdbcDataAdapter
    Public dsSection As New DataSet
    Public daQuestion As New OdbcDataAdapter
    Public dsQuestion As New DataSet
    Public daQuesAnswer As New OdbcDataAdapter
    Public dsQuesAnswer As New DataSet
    Public daSectAnswer As New OdbcDataAdapter
    Public dsSectAnswer As New DataSet
    Public daAssessAnswer As New OdbcDataAdapter
    Public dsAssessAnswer As New DataSet
    Public inedit As Boolean
    Private AssessmentsConnection As New OdbcConnection(strconn)
    Private AssessmentsCmd As OdbcCommand
    Dim AssessmentsTrans As OdbcTransaction
    Private SectionConnection As New OdbcConnection(strconn)
    Private SectionCmd As OdbcCommand
    Dim SectionTrans As OdbcTransaction
    Private QuestionConnection As New OdbcConnection(strconn)
    Private QuestionCmd As OdbcCommand
    Dim QuestionTrans As OdbcTransaction
    Private QuesAnswerConnection As New OdbcConnection(strconn)
    Private QuesAnswerCmd As OdbcCommand
    Dim QuesAnswerTrans As OdbcTransaction
    Private SectAnswerConnection As New OdbcConnection(strconn)
    Private SectAnswerCmd As OdbcCommand
    Dim SectAnswerTrans As OdbcTransaction
    Private AssessAnswerConnection As New OdbcConnection(strconn)
    Private AssessAnswerCmd As OdbcCommand
    Dim AssessAnswerTrans As OdbcTransaction
    Public QuesAnswerTransCommitted, SectAnswerTransCommitted, AssessAnswerTransCommitted, QuestionTransCommitted, SectionTransCommitted, AssessmentsTransCommitted As Boolean
    Private AssessmentQuesAnsweredKey, SectionQuesAnsweredKey, QuestionQuesAnsweredKey As Integer
    Private CanInsertAssessments As Boolean = False
    Private CanInsertSections As Boolean = False
    Private CanInsertQuestions As Boolean = False
    Private CanInsertAnswers As Boolean = False
    Private CanEditAssessments As Boolean = False
    Private CanEditSections As Boolean = False
    Private CanEditQuestions As Boolean = False
    Private CanEditAnswers As Boolean = False
    Private CanDeleteAssessments As Boolean = False
    Private CanDeleteSections As Boolean = False
    Private CanDeleteQuestions As Boolean = False
    Private CanDeleteAnswers As Boolean = False
    Private Ing1Edit As Boolean = False
    Private Ing2Edit As Boolean = False
    Private Ing3Edit As Boolean = False
    Private Ing4Edit As Boolean = False
    Private Ing5Edit As Boolean = False
    Private Ing6Edit As Boolean = False

    Private Sub AssessLib_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

    End Sub
End Class
