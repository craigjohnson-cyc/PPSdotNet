Imports System.Data.Odbc
Imports System.IO
Module PersonalGoalsReport
    Public Sub GoalRpt(ByRef wc As String)
        If wp2use = "WINWORD" Then
            GoalRptMSW(wc)
        Else
            GoalRptWP(wc)
        End If

    End Sub

    Public Sub GoalRptMSW(ByRef WhereClause As String)
        Dim oWord As Object
        Dim GotWord As Boolean
        Try
            oWord = CreateObject("Word.Application")
            GotWord = True
        Catch ex As Exception
            GotWord = False
            MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine")
        End Try
        With oWord
            .Documents.Add()
            .Visible = True
            With .Selection.PageSetup
                .LineNumbering.Active = wdFalse
                .Orientation = wdOrientPortrait
                .TopMargin = InchesToPoints(1)
                .BottomMargin = InchesToPoints(0.5)
                .LeftMargin = InchesToPoints(0.5)
                .RightMargin = InchesToPoints(0.5)
                .Gutter = InchesToPoints(0)
                .HeaderDistance = InchesToPoints(0.5)
                .FooterDistance = InchesToPoints(0.5)
                .PageWidth = InchesToPoints(8.5)
                .PageHeight = InchesToPoints(11)
                .FirstPageTray = wdPrinterDefaultBin
                .OtherPagesTray = wdPrinterDefaultBin
                .SectionStart = wdSectionNewPage
                .OddAndEvenPagesHeaderFooter = wdFalse
                .DifferentFirstPageHeaderFooter = wdFalse
                .VerticalAlignment = wdAlignVerticalTop
                .SuppressEndnotes = wdFalse
                .MirrorMargins = wdFalse
                '!'	    .TwoPagesOnOne = wdFalse
                '!'	    .BookFoldPrinting = wdFalse
                '!'	    .BookFoldRevPrinting = wdFalse
                '!'	    .BookFoldPrintingSheets = 1
                '!'	    .GutterPos = wdGutterPosLeft
            End With

            .WindowState = wdWindowStateMaximize
            .ActiveWindow.DisplayScreenTips = 0
            .ActiveWindow.View.ShowFieldCodes = 0
            .Options.PrintFieldCodes = 0
            .ActiveWindow.ActivePane.DisplayRulers = 0
            If .Assistant.Visible Then
                .Assistant.Visible = False
            End If
            If .Assistant.Visible Then
                .Assistant.Visible = False
            End If
            '* Set up Header
            If .ActiveWindow.View.SplitSpecial <> wdPaneNone Then
                .ActiveWindow.Panes(2).Close()
            End If
            If .ActiveWindow.ActivePane.View.Type = wdNormalView Or .ActiveWindow.ActivePane.View.Type = wdOutlineView Then
                .ActiveWindow.ActivePane.View.Type = wdPrintView
            End If
            .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
            .Selection.ParagraphFormat.TabStops.ClearAll()
            .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(3.5), wdAlignTabCenter, wdTabLeaderSpaces)
            .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(7.08), wdAlignTabRight, wdTabLeaderSpaces)
        End With
    End Sub

    Public Sub GoalRptWP(ByRef WhereClause As String)

    End Sub
End Module
