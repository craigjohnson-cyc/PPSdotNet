Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection

Public Class cusBehaviorAssessLib

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oAssessLib As cntAssessLib

    'Data Adapters
    Friend daAssessments As New OdbcDataAdapter
    Friend daSection As New OdbcDataAdapter
    Friend daQuestion As New OdbcDataAdapter
    Friend daQuesAnswer As New OdbcDataAdapter
    Friend daSectAnswer As New OdbcDataAdapter
    Friend daAssessAnswer As New OdbcDataAdapter

    'Data Sets
    Friend dsAssessments As New DataSet
    Friend dsSection As New DataSet
    Friend dsQuestion As New DataSet
    Friend dsQuesAnswer As New DataSet
    Friend dsSectAnswer As New DataSet
    Friend dsAssessAnswer As New DataSet

    'Connections
    Private AssessmentsConnection As New OdbcConnection(strconn)
    Private SectionConnection As New OdbcConnection(strconn)
    Private QuestionConnection As New OdbcConnection(strconn)
    Private QuesAnswerConnection As New OdbcConnection(strconn)
    Private SectAnswerConnection As New OdbcConnection(strconn)
    Private AssessAnswerConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private AssessmentsCmd As OdbcCommand
    Private SectionCmd As OdbcCommand
    Private QuestionCmd As OdbcCommand
    Private QuesAnswerCmd As OdbcCommand
    Private SectAnswerCmd As OdbcCommand
    Private AssessAnswerCmd As OdbcCommand
    Private AssessmentsInsertCmd As OdbcCommand
    Private AssessmentsUpdateCommand As OdbcCommand
    Private AssessmentsDeleteCommand As OdbcCommand
    Private SectionInsertCommand As OdbcCommand
    Private SectionUpdateCommand As OdbcCommand
    Private SectionDeleteCommand As OdbcCommand

    'ODBC Transactions
    Private AssessmentsTrans As OdbcTransaction
    Private SectionTrans As OdbcTransaction
    Private QuestionTrans As OdbcTransaction
    Private QuesAnswerTrans As OdbcTransaction
    Private SectAnswerTrans As OdbcTransaction
    Private AssessAnswerTrans As OdbcTransaction

    'Transaction Flags
    Private QuesAnswerTransCommitted As Boolean
    Private SectAnswerTransCommitted As Boolean
    Private AssessAnswerTransCommitted As Boolean
    Private QuestionTransCommitted As Boolean
    Private SectionTransCommitted As Boolean
    Private AssessmentsTransCommitted As Boolean

    Friend inedit As Boolean

    Private AssessmentQuesAnsweredKey As Integer
    Private SectionQuesAnsweredKey As Integer
    Private QuestionQuesAnsweredKey As Integer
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

    Friend Sub ActionOnAssessLib_Load(ByRef oCtrl As cntAssessLib, ByRef oForm As PPSDotNet.Form1)

        oAssessLib = oCtrl
        oMainForm = oForm

        With oAssessLib
            .Visible = True

        End With 'oAssessLib

    End Sub 'ActionOnAssessLib_Load


End Class
