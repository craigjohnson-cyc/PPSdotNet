'Imports System.Data.Odbc
'Imports System.IO
'Imports PPSGlobal
'Imports System.Reflection
'Module Pnote3


'    Public c_begin, c_end, nra, nbf As Date
'    Public amp, days, patt, sym, colr As Integer
'    Private x As Integer
'    Public base, WhereClause, BinKey, SameClient As String
'    Public CloseConnection, toledya, pass1, Bail As Boolean
'    Public san, DevOut, DevPrinName As String
'    Public DidOne As Boolean
'    Public Structure struProgNote
'        Public NoteDate As Date
'        Public Fname As String
'        Public Mname As String
'        Public Lname As String
'        Public ClientNo As String
'        Public BhvIntrval As String
'        Public BehavObjNo As String
'        Public Client_Key As Integer
'        Public ObjNo As String
'        Public ObjObjNo As String
'        Public Obj_Key As Integer
'        Public ProgTitle As String
'        Public UseBaselin As Boolean
'        Public UseSubTarg As Boolean
'        Public BaseStep As Double
'        Public SubTarStep As Double
'        Public eInitial As String
'        Public Mon_Ending As Date
'        Public Mon_Begins As Date
'        Public Prog_Note As String
'        Public Llast As String
'        Public DailyGraf As Boolean
'        Public AllMonth As Boolean
'        Public NoteText As String
'        Public Positionn As String
'        Public BehavTitle As String
'        Public Ffirst As String
'        Public Middle As String
'        Public Writer_Key As Integer
'        Public Prognote_Key As Integer
'        Public NoteSignature As String
'        Public SigValid As Boolean
'        Public StafFirst As String
'        Public StafLast As String
'        Public RevStatus As String
'        Public ProgMeasur As Integer
'        Public ChainType As Integer
'        Public Monsess As Double
'    End Structure
'    Public ProgNoteRay() As struProgNote

'    Public Sub Pnote3()
'        Dim da_PrintNote As New OdbcDataAdapter
'        Dim ds_PrintNote As New DataSet
'        Dim PrintNote_Connection As New OdbcConnection(strconn)
'        Dim PrintNote_Cmd As OdbcCommand
'        Dim da_PublicKey As New OdbcDataAdapter
'        Dim ds_PublicKey As New DataSet
'        Dim PublicKey_Cmd As OdbcCommand
'        Dim da_Staff As New OdbcDataAdapter
'        Dim ds_Staff As New DataSet
'        Dim Staff_Cmd As OdbcCommand
'        Dim oq, oqw, oord, oquery As String
'        Dim FoundGoodSig As Boolean
'        Bail = False
'        If nra = #1/1/1900# Then
'            nra = Now
'        End If
'        base = "PXP"
'        toledya = False
'        'declare sbrowse[50]   'can't find this array used anywhere
'        pass1 = True
'        'modify window screen noclose
'        Try
'            PrintNote_Connection.Open()
'            PrintNote_Cmd = PrintNote_Connection.CreateCommand
'            PublicKey_Cmd = PrintNote_Connection.CreateCommand
'            Staff_Cmd = PrintNote_Connection.CreateCommand
'            CloseConnection = True
'        Catch ex As Exception
'            MsgBox("Error:  Unable to open connection for PrintNote table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
'        End Try
'        oq = "select prognote.notedate,clients.fname,clients.mname,clients.lname,clients.clientno,clients.bhvintrval,clients.behavobjno,prognote.client_key,prognote.objno,objectiv.objno as objobjno,objectiv.obj_key,objectiv.progtitle,"
'        oq = oq + "objectiv.usebaselin,objectiv.usesubtarg,objectiv.basestep,objectiv.subtarstep,prognote.einitial,prognote.mon_ending,prognote.mon_begins,prognote.prog_note,staff.llast,sysinfo.dailygraf,sysinfo.allmonth,sysinfo.notetext,staff.positionn,"
'        oq = oq + "clients.behavtitle,staff.ffirst,staff.middle,prognote.writer_key,prognote.prognote_key,prognote.notesignature, CAST(0 as bit) as sigvalid, prognote.staffirst, prognote.staflast, prognote.revstatus, objectiv.progmeasur, objectiv.chaintype, "
'        oq = oq + "prognote.monsess from prognote left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key, sysinfo"
'        oq = oq.ToUpper
'        oqw = ""
'        oord = " order by clients.lname,clients.fname,prognote.objno"
'        oord = oord.Trim
'        If "" = oqw Then
'            oqw = WhereClause.ToUpper
'        Else
'            If WhereClause = Nothing AndAlso "" = WhereClause Then
'            Else
'                oqw = oqw + WhereClause.Replace(" WHERE ", " AND ") 'stuff(WhereClause, at(" WHERE ", WhereClause), 6, " AND ")
'            End If
'        End If
'        oquery = oq + oqw + oord
'        Try
'            PrintNote_Cmd.CommandText = oquery
'            da_PrintNote.SelectCommand = PrintNote_Cmd
'            da_PrintNote.Fill(ds_PrintNote, "PrintNote")
'        Catch ex As Exception
'            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PrintNote")
'            Dim wcs As Boolean = StrToFile(oquery, "pnote3.err")
'            Try
'                PrintNote_Connection.Close()
'            Catch ex2 As Exception

'            End Try
'        End Try
'        If ds_PrintNote.Tables(0).Rows.Count > 0 Then
'            Dim z, PageNo, MasterPageNo As Integer
'            z = 0
'            pageno = 0
'            masterpageno = 0
'            ReDim ProgNoteRay(ds_PrintNote.Tables(0).Rows.Count - 1)
'            For z = 0 To ds_PrintNote.Tables(0).Rows.Count - 1 'Do While Not oPrintnote.eof
'                ProgNoteRay(z).NoteDate = ds_PrintNote.Tables(0).Rows(z)(0)
'                ProgNoteRay(z).Fname = ds_PrintNote.Tables(0).Rows(z)(1)
'                ProgNoteRay(z).Mname = ds_PrintNote.Tables(0).Rows(z)(2)
'                ProgNoteRay(z).Lname = ds_PrintNote.Tables(0).Rows(z)(3)
'                ProgNoteRay(z).ClientNo = ds_PrintNote.Tables(0).Rows(z)(4)
'                ProgNoteRay(z).BhvIntrval = ds_PrintNote.Tables(0).Rows(z)(5)
'                ProgNoteRay(z).BehavObjNo = ds_PrintNote.Tables(0).Rows(z)(6)
'                ProgNoteRay(z).Client_Key = ds_PrintNote.Tables(0).Rows(z)(7)
'                ProgNoteRay(z).ObjNo = ds_PrintNote.Tables(0).Rows(z)(8)
'                ProgNoteRay(z).ObjObjNo = ds_PrintNote.Tables(0).Rows(z)(9)
'                ProgNoteRay(z).Obj_Key = ds_PrintNote.Tables(0).Rows(z)(10)
'                ProgNoteRay(z).ProgTitle = ds_PrintNote.Tables(0).Rows(z)(11)
'                ProgNoteRay(z).UseBaselin = ds_PrintNote.Tables(0).Rows(z)(12)
'                ProgNoteRay(z).UseSubTarg = ds_PrintNote.Tables(0).Rows(z)(13)
'                ProgNoteRay(z).BaseStep = ds_PrintNote.Tables(0).Rows(z)(14)
'                ProgNoteRay(z).SubTarStep = ds_PrintNote.Tables(0).Rows(z)(15)
'                ProgNoteRay(z).einitial = ds_PrintNote.Tables(0).Rows(z)(16)
'                ProgNoteRay(z).Mon_Ending = ds_PrintNote.Tables(0).Rows(z)(17)
'                ProgNoteRay(z).Mon_Begins = ds_PrintNote.Tables(0).Rows(z)(18)
'                ProgNoteRay(z).Prog_Note = ds_PrintNote.Tables(0).Rows(z)(19)
'                ProgNoteRay(z).Llast = ds_PrintNote.Tables(0).Rows(z)(20)
'                ProgNoteRay(z).DailyGraf = ds_PrintNote.Tables(0).Rows(z)(21)
'                ProgNoteRay(z).AllMonth = ds_PrintNote.Tables(0).Rows(z)(22)
'                ProgNoteRay(z).NoteText = ds_PrintNote.Tables(0).Rows(z)(23)
'                ProgNoteRay(z).Positionn = ds_PrintNote.Tables(0).Rows(z)(24)
'                ProgNoteRay(z).BehavTitle = ds_PrintNote.Tables(0).Rows(z)(25)
'                ProgNoteRay(z).Ffirst = ds_PrintNote.Tables(0).Rows(z)(26)
'                ProgNoteRay(z).Middle = ds_PrintNote.Tables(0).Rows(z)(27)
'                ProgNoteRay(z).Writer_Key = ds_PrintNote.Tables(0).Rows(z)(28)
'                ProgNoteRay(z).Prognote_Key = ds_PrintNote.Tables(0).Rows(z)(29)
'                ProgNoteRay(z).NoteSignature = ds_PrintNote.Tables(0).Rows(z)(30)
'                ProgNoteRay(z).SigValid = ds_PrintNote.Tables(0).Rows(z)(31)
'                ProgNoteRay(z).StafFirst = ds_PrintNote.Tables(0).Rows(z)(32)
'                ProgNoteRay(z).StafLast = ds_PrintNote.Tables(0).Rows(z)(33)
'                ProgNoteRay(z).RevStatus = ds_PrintNote.Tables(0).Rows(z)(34)
'                ProgNoteRay(z).ProgMeasur = ds_PrintNote.Tables(0).Rows(z)(35)
'                ProgNoteRay(z).ChainType = ds_PrintNote.Tables(0).Rows(z)(36)
'                ProgNoteRay(z).Monsess = ds_PrintNote.Tables(0).Rows(z)(37)
'                foundgoodsig = False
'                If "" <> ProgNoteRay(z).NoteSignature Then
'                    Dim binsig As String = hextobinarystring(ProgNoteRay(z).NoteSignature)
'                    If "" <> binsig Then
'                        Dim pkq As String = "SELECT PUBLICKEY.CRYPTOPUBLICKEY FROM PUBLICKEY WHERE PUBLICKEY.STAFF_KEY = " + ProgNoteRay(z).Writer_Key.ToString.Trim
'                        Try
'                            PublicKey_Cmd.CommandText = pkq
'                            da_PublicKey.SelectCommand = PublicKey_Cmd
'                            da_PublicKey.Fill(ds_PublicKey, "PublicKey")
'                        Catch ex As Exception
'                            MsgBox("Error:  Unable to execute " & pkq & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PublicKey")
'                        End Try
'                        Dim sq As String = "SELECT STAFF.FFIRST, STAFF.MIDDLE, STAFF.LLAST FROM PUBLICKEY,STAFF WHERE STAFF.STAFF_KEY = " + ProgNoteRay(z).Writer_Key.ToString.Trim
'                        Try
'                            Staff_Cmd.CommandText = sq
'                            da_Staff.SelectCommand = Staff_Cmd
'                            da_Staff.Fill(ds_Staff, "Staff")
'                        Catch ex As Exception
'                            MsgBox("Error:  Unable to execute " & pkq & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Staff")
'                        End Try
'                        FoundGoodSig = False
'                        If ds_PublicKey.Tables(0).Rows.Count < 0 Then
'                            Dim zz As Integer
'                            MsgBox("uncommend code to veryif signature", MsgBoxStyle.OkOnly)
'                            'For zz = 0 To ds_PublicKey.Tables(0).Rows.Count - 1
'                            '    BinKey = hextobinarystring(ds_PublicKey.Tables(0).Rows(zz)(0))
'                            '    Dim vSig As Single = verifysignature(ProgNoteRay(zz).Prog_Note, ProgNoteRay(zz).Prog_Note.Length, BinKey, BinKey.Length, binsig, binsig.Length)
'                            '    FoundGoodSig = vSig <> 0
'                            '    If FoundGoodSig Then
'                            '        Exit For
'                            '    End If
'                            'Next
'                            ds_PublicKey.Clear()
'                            ds_PublicKey.Dispose()
'                            da_PublicKey.Dispose()
'                            ds_Staff.Clear()
'                            ds_Staff.Dispose()
'                            da_Staff.Dispose()
'                        End If
'                    End If
'                End If
'                ProgNoteRay(z).SigValid = FoundGoodSig
'            Next
'            ds_PrintNote.Clear()
'            ds_PrintNote.Dispose()
'            da_PrintNote.Dispose()
'            Try
'                PrintNote_Connection.Close()
'            Catch ex2 As Exception

'            End Try
'            Dim MsgBoxText As String
'            MsgBoxText = "Module:  pnote3" + Chr(13) + Chr(10)
'            MsgBoxText = MsgBoxText + "Procedure:  pnote3" + Chr(13) + Chr(10)
'            MsgBoxText = MsgBoxText + "Fox code:  "
'            san = "P"
'            didone = z > 0
'            If DidOne Then
'                MsgBox(MsgBoxText + "set print font 'Arial',12 ", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
'                'set print font "Arial",12
'                If DevOut = "PRINT" Then
'                    If "" = DevPrinName Then
'                        MsgBox(MsgBoxText + "set printer to default ", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
'                        'set printer to default
'                    Else
'                        MsgBox(MsgBoxText + "set printer to name '&devprinname' ", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
'                        'set printer to name "&devprinname"
'                    End If
'                End If
'                'set devi to &devout
'                'set print font "Arial",12
'                Dim OutStr As String = "MsgBoxText + " 'set devi to &devout' " + Chr(13) + Chr(10)
'                OutStr = "And: 'set print font 'Arial',12"
'                MsgBox(OutStr, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
'            Else
'                MsgBox("No notes were found to print", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
'            End If
'            If z > 0 Then
'                SameClient = ProgNoteRay(1).ClientNo
'            End If
'            For x = 1 To z
'                'If inkey() = 27 Then
'                '    If MsgBox("Cancel Print?", MsgBoxStyle.YesNo) = MsgBoxResult.Yes Then
'                '        Exit For
'                '    End If
'                'End If
'                PageNo = PageNo + 1
'                MasterPageNo = MasterPageNo + 1
'                '@  1,0 say ""
'                If Not SameClient = ProgNoteRay(1).ClientNo Then
'                    'If isduplexing() and mod(masterpageno, 2) = 0 Then
'                    '    @ 0, 2 say "" font "Arial", 8 style "NT"
'                    '    @  1,0 say ""
'                    '    PageNo = PageNo + 1
'                    '    MasterPageNo = MasterPageNo + 1
'                    'End If
'                End If
'                SameClient = ProgNoteRay(x).ClientNo
'                If ProgNoteRay(x).Llast.Equals(System.DBNull.Value) Then
'                    ProgNoteRay(x).Llast = ""
'                End If
'                If ProgNoteRay(x).Ffirst.Equals(System.DBNull.Value) Then
'                    ProgNoteRay(x).Ffirst = ""
'                End If
'                If ProgNoteRay(x).Middle.Equals(System.DBNull.Value) Then
'                    ProgNoteRay(x).Middle = ""
'                End If
'                stepsngraf(x)
'            Next
'            'modify window screen close
'            MsgBox(MsgBoxText + "modify window screen close ", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
'            'If DidOne Then
'            '    If DevOut = "PRINT" Then
'            '        set print to
'            '        set print off
'            '    Else
'            '        @  1,0 say ""
'            '    End If
'            'End If
'            'set devi to scre
'        End If
'        '*'	oPrintnote.close
'        '*'	oPrintnote=""
'        '*'	release oPrintnote
'        '*'	oConnection.close
'        '*'	oConnection=""
'        '*'	release oConnection
'    End Sub
'    Public Sub stepsngraf(ByVal x As Integer)

'        ' 0. NoteDate
'        ' 1. Fname 
'        ' 2. Mname 
'        ' 3. Lname 
'        ' 4. ClientNo
'        ' 5. BhvIntrval
'        ' 6. BehavObjNo
'        ' 7. Client_Key
'        ' 8. ObjNo 
'        ' 9. ObjObjNo
'        '10. Obj_Key 
'        '11. ProgTitle
'        '12. UseBaselin
'        '13. UseSubTarg
'        '14. BaseStep 
'        '15. SubTarStep
'        '16. einitial 
'        '17. Mon_Ending
'        '18. Mon_Begins
'        '19. Prog_Note
'        '20. Llast
'        '21. DailyGraf
'        '22. AllMonth
'        '23. NoteText
'        '24. Positionn
'        '25. BehavTitle
'        '26. Ffirst 
'        '27. Middle 
'        '28. Writer_Key
'        '29. Prognote_Key 
'        '30. NoteSignature
'        '31. SigValid 
'        '32. StafFirst 
'        '33. StafLast 
'        '34. RevStatus 
'        '35. ProgMeasur 
'        '36. ChainType
'        '37. Monsess 

'        Dim vt As String
'        vt = "Progress Note for " + GetMonthName(ProgNoteRay(x).Mon_Begins) + " " + DatePart(DateInterval.Day, ProgNoteRay(x).Mon_Begins).ToString.Trim + ", " + DatePart(DateInterval.Year, ProgNoteRay(x).Mon_Begins).ToString.Trim
'        vt = vt + " - " + GetMonthName(ProgNoteRay(x).Mon_Ending) + " " + DatePart(DateInterval.Day, ProgNoteRay(x).Mon_Ending).ToString.Trim + ", " + DatePart(DateInterval.Year, ProgNoteRay(x).Mon_Ending).ToString.Trim
'        vt = vt + "     " + ProgNoteRay(x).RevStatus
'        If ProgNoteRay(x).SigValid Then
'            vt = vt + " - " + ProgNoteRay(x).NoteDate.ToString.Trim
'        Else
'            vt = vt + " - Draft"
'        End If
'        '@ prow()+1.5,2 say vt font "Arial",12 style "T" color rgb(0,0,0,255,255,255)

'        'vtC=trim(prognoteray[x,2])+trim(' '+prognoteray[x,3])+" "+trim(prognoteray[x,4])
'        'vtC=vtC+",   #"+prognoteray[x,5]
'        '@ prow()+1,2 say vtC font "Arial",12 style "T" color rgb(0,0,0,255,255,255)

'        '@ prow()+1,2   say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        'if prognoteray[x,9]==prognoteray[x,7]
'        '  @ prow()+1.6,2 say " Objective #"+trim(prognoteray[x,9])+" - "+trim(rtrim(prognoteray[x,26]))+" " font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        Else
'        '  @ prow()+1.6,2 say " Objective #"+trim(ltrim(prognoteray[x,9]))+" - "+trim(rtrim(prognoteray[x,12]))+" " font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        End If
'        'if prognoteray[x,22]
'        '            nmses = 1
'        '  c_begin=prognoteray[x,19]
'        '  c_end=prognoteray[x,18]
'        '            propname = base + LTrim(Str(foolya, 5)) + ".BMP"


'        '  if prognoteray[x,9]==prognoteray[x,7]
'        '                nmses = 2
'        '    do bmpmaker2 with propname
'        '  else
'        '                    grafwin2 = 0
'        '    do snapshot2 with propname
'        '  endif
'        '            foolya = foolya + 1
'        '            If nmses > 1 Then
'        '                fhp = fontmetric(1, "Arial", 12) * 3
'        '                fwp = fontmetric(6, "Arial", 12) * 3
'        '    @ prow()+1.3,2 say propname bitmap size 768/fhp,1888/fwp isometric
'        '    @ prow()+14.2,2   say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '            End If
'        '  erase &propname
'        '        End If

'        'if prognoteray[x,23]  and   not  (prognoteray[x,9]==prognoteray[x,7]  and  prognoteray[x,22])
'        '            backp = recno()
'        '            propname = base + LTrim(Str(foolya, 5)) + ".BMP"
'        '  if  not  prognoteray[x,9]==prognoteray[x,7]
'        '                grafwin2 = 0
'        '    do allmons2 with propname
'        '                    foolya = foolya + 1
'        '                    fhp = fontmetric(1, "Arial", 12) * 3
'        '                    fwp = fontmetric(6, "Arial", 12) * 3
'        '    @ prow()+1.3,2 say propname bitmap size 768/fhp,1888/fwp isometric
'        '    @ prow()+14.2,2 say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '    erase &propname
'        '  endif
'        '        End If
'        'if prognoteray[x,24]
'        '  set memowidth to 68
'        '            _mline = 0
'        '  noteout=strtran(prognoteray[x,20],chr(141),"")
'        '            numlines = memlines(noteout)
'        '  @ prow()+1.6,3 say dtoc(prognoteray[x,1]) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '            For lines = 1 To numlines
'        '    @ prow(),20 say mline(noteout,1,_mline) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '    @ prow()+1,0 say ""
'        '                If prow() > 47 Then
'        '                    pageno = pageno + 1
'        '                    masterpageno = masterpageno + 1
'        '                    eject()
'        '      vtA=" Progress Note for "+cmonth(prognoteray[x,19])+" "+ltrim(str(day(prognoteray[x,19])))+", "+ltrim(str(year(prognoteray[x,19])))
'        '      vtA=vtA+" - "+cmonth(prognoteray[x,18])+" "+ltrim(str(day(prognoteray[x,18])))+", "+ltrim(str(year(prognoteray[x,18])))
'        '      vtA=vtA+"     "+prognoteray[x,35]
'        '      if prognoteray[x,32]
'        '        vtA=vtA+" - "+dtoc(prognoteray[x,1])
'        '                    Else
'        '                        vtA = vtA + " - Draft"
'        '                    End If
'        '      @ prow()+1.5,2 say vtA font "Arial",12 style "T" color rgb(0,0,0,255,255,255)

'        '      vtB=trim(prognoteray[x,2])+trim(" "+prognoteray[x,3])+" "+trim(prognoteray[x,4])
'        '      vtB=vtB+",   #"+prognoteray[x,5]
'        '      @ prow()+1,2 say vtB font "Arial",12 style "T" color rgb(0,0,0,255,255,255)

'        '      @ prow()+1,2   say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '      if prognoteray[x,9]==prognoteray[x,7]
'        '        @ prow()+1.6,2 say " Objective #"+trim(ltrim(prognoteray[x,9]))+" - "+trim(rtrim(prognoteray[x,26]))+" " font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '                    Else
'        '        @ prow()+1.6,2 say " Objective #"+trim(ltrim(prognoteray[x,9]))+" - "+trim(rtrim(prognoteray[x,12]))+" " font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '                    End If
'        '      @ prow()+1.6,3 say "" font "Arial",12
'        '                End If
'        '            Next
'        '        Else
'        '  @ prow()+1,7 say dtoc(prognoteray[x,1]) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        End If

'        '        '** test for Crypto API valid signature
'        'if prognoteray[x,32]
'        '  @  prow()+2.0,38  say  "Electronically signed by "+trim(prognoteray[x,27])+trim(' '+prognoteray[x,28])+' '+prognoteray[x,21] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '  @  prow()+1.2,63  say  prognoteray[x,25] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        Else
'        '  newobjno=prognoteray[x,9]
'        '            If newobjno = LTrim(newobjno) Then
'        '                oldobjno = subs(newobjno, 1, 6)
'        '            Else
'        '                oldobjno = Str(Val(newobjno), 6)
'        '            End If
'        '  if verifysig(prognoteray[x,17],prognoteray[x,29],prognoteray[x,5]+oldobjno+dtos(prognoteray[x,18]))
'        '    @  prow()+2.0,38  say  "Electronically initialed by "+trim(prognoteray[x,27])+trim(' '+prognoteray[x,28])+' '+prognoteray[x,21] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '    @  prow()+1.2,63  say  prognoteray[x,25] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '            Else
'        '    if isnull(prognoteray[x,21])  or  ""=prognoteray[x,21]
'        '      @  prow()+2.0,63  say  trim(prognoteray[x,33])+' '+prognoteray[x,34] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '                Else
'        '      @  prow()+2.0,63  say  trim(prognoteray[x,27])+trim(' '+prognoteray[x,28])+' '+prognoteray[x,21] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '      @  prow()+1.2,63  say  prognoteray[x,25] font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '                End If
'        '            End If
'        '        End If
'        '@  prow()+1.6,2   say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        'markprint="UPDATE PROGNOTE SET PRINTED=1 WHERE PROGNOTE_KEY = "+ltrim(str(prognoteray[x,30]))
'        'do getconn
'        '            oConnection.Execute(markprint)
'        'do dropconn

'    End Sub
'    Public Sub report_o()
'        Dim c_begin, c_end As Date
'        Dim amp, days, patt, sym, colr As Integer
'        base = "PXP"
'        toledya = False
'        '        elog = ""
'        'do getconn
'        '            oPrintnote = CreateObject("ADODB.Recordset")
'        '            oPrintnote.ActiveConnection = oConnection
'        '* query does not presently include behavior notes
'        '*cn1q="select (select top 1 prognote.prognote_key from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) as PROGNOTE_KEY into #CURRNOTE from objectiv where (select top 1 prognote.prognote_key from prognote where "
'        '*cn1q=cn1q+"prognote.obj_key=objectiv.obj_key order by mon_ending desc) is not null"
'        '*oRet=oConnection.Execute(cn1q)
'        '*cn2q="INSERT #CURRNOTE SELECT (SELECT TOP 1 PROGNOTE.PROGNOTE_KEY FROM PROGNOTE WHERE PROGNOTE.OBJ_KEY=0 AND PROGNOTE.CLIENT_KEY=CLIENTS.CLIENT_KEY ORDER BY MON_ENDING DESC) AS PROGNOTE_KEY FROM CLIENTS WHERE (SELECT TOP 1 prognote.prognote_key "
'        '*cn2q=cn2q+"FROM PROGNOTE WHERE PROGNOTE.OBJ_KEY=0 AND PROGNOTE.CLIENT_KEY=CLIENTS.CLIENT_KEY ORDER BY MON_ENDING DESC) IS NOT NULL"
'        '*oConnection.Execute(cn2q)
'        '*oq="select prognote.notedate, clients.fname, clients.mname, clients.lname, clients.clientno, clients.bhvintrval, clients.behavobjno, clients.client_key, prognote.objno, objectiv.objno as objobjno, objectiv.obj_key, objectiv.progtitle, "
'        '*oq=oq+"objectiv.usebaselin, objectiv.usesubtarg, objectiv.basestep, objectiv.subtarstep, prognote.einitial, prognote.mon_ending, prognote.mon_begins, prognote.prog_note, staff.llast, sysinfo.dailygraf, sysinfo.allmonth, sysinfo.notetext, staff.positionn, "
'        '*oq=oq+"clients.behavtitle, staff.ffirst, staff.middle, staff.staff_key, prognote.prognote_key, objectiv.progsteps, objectiv.progstepscount from #CURRNOTE join prognote on #CURRNOTE.PROGNOTE_KEY=PROGNOTE.PROGNOTE_KEY "
'        '*oq=oq+"left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key, sysinfo"

'        '            oq = "select prognote.notedate, clients.fname, clients.mname, clients.lname, clients.clientno, clients.bhvintrval, clients.behavobjno, clients.client_key, prognote.objno, objectiv.objno as objobjno, objectiv.obj_key, objectiv.progtitle, "
'        '            oq = oq + "objectiv.usebaselin, objectiv.usesubtarg, objectiv.basestep, objectiv.subtarstep, prognote.einitial, prognote.mon_ending, prognote.mon_begins, prognote.prog_note, staff.llast, sysinfo.dailygraf, sysinfo.allmonth, sysinfo.notetext, "
'        '            oq = oq + "staff.positionn, clients.behavtitle, staff.ffirst, staff.middle, staff.staff_key, prognote.prognote_key, objectiv.progsteps, objectiv.progstepscount, objectiv.progmeasur, objectiv.chaintype from prognote "
'        '            oq = oq + "left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key, sysinfo"

'        '            oq = upper(oq)
'        '            oqw = " where ( prognote.prognote_key in (select top 1 prognote.prognote_key from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) "
'        '            oqw = oqw + "or prognote.prognote_key in (select top 1 prognote.prognote_key from prognote where prognote.obj_key=0 and prognote.client_key=clients.client_key order by mon_ending desc) )"
'        '            oord = " order by clients.lname,clients.fname,prognote.objno"
'        '            oord = upper(oord)
'        '            If "" = oqw Then
'        '                oqw = upper(whereclause)
'        '            Else
'        '                If "" = whereclause Then
'        '                Else
'        '                    oqw = oqw + stuff(whereclause, at(" WHERE ", whereclause), 6, " AND ")
'        '                End If
'        '            End If
'        '            oquery = oq + oqw + oord
'        '            oPrintnote.open(oquery, , 1, 3)
'        'for each error in oConnection.Errors
'        '  if error.number<>0
'        '    elog=elog+error.description+transform(error.number)+chr(13)+chr(10)
'        '                End If
'        'next error
'        '            If "" <> elog Then
'        '                wcs = StrToFile(oquery, "report_o.err")
'        '                timedmessage(elog)
'        '            Else
'        '                If Not oPrintnote.eof Then
'        '    set print font "Arial",12
'        '    declare sbrowse[50]
'        '    set devi to &devout
'        '                    masterpageno = 0
'        '                    sameclikey = oPrintnote.fields("client_key").value
'        '                    Do While Not oPrintnote.eof
'        '                        ky = oPrintnote.fields("clientno").value + oPrintnote.fields("objno").value
'        '      if oPrintnote.fields("clientno").value+oPrintnote.fields("objno").value = ky   or  (oPrintnote.fields("clientno").value=oPrintnote.fields("clientno").value  and  oPrintnote.fields("objno").value = oPrintnote.fields("behavobjno").value  and  dtoc(oPrintnote.fields("mon_ending").value)<>'  ')
'        '        if oPrintnote.fields("objno").value==oPrintnote.fields("behavobjno").value  and  false
'        '                                If Not toledya Then
'        '                                    timedmessage("Behavior Data has been disabled by the System Manager.  We are unable to print Behavior Progress notes at this time")
'        '                                    toledya = True
'        '                                End If
'        '                            Else
'        '          do stepngraf
'        '                                    If devout = "PRINT" Then
'        '            set print to
'        '            set print font "Arial",12
'        '                                    Else
'        '            @  1,0 say ""
'        '                                        masterpageno = masterpageno + 1
'        '                                    End If
'        '        endif
'        '                        End If
'        '                        oPrintnote.MoveNext()
'        '                        enddo()
'        '    set devi to scre
'        '  else
'        '                        timedmessage("No graphs found to print")
'        '  endif
'        '            End If
'        '            release(c_begin, c_end)
'        '            oPrintnote.close()
'        '            oPrintnote = ""
'        '            release(oPrintnote)
'        '*oConnection.Execute("DROP TABLE #CURRNOTE")
'        'do dropconn

'    End Sub
'    Public Sub stepngraf(ByVal x As Integer)
'        '        If Not sameclikey = oPrintnote.fields("client_key").value Then
'        '            If isduplexing() and mod(masterpageno, 2) = 0 Then
'        '    @ 0, 2 say "" font "Arial", 8 style "NT"
'        '    @  1,0 say ""
'        '                masterpageno = masterpageno + 1
'        '            End If
'        '        End If
'        '        vtD = "Progress Graphs for " + cmonth(oPrintnote.fields("mon_begins").value) + " " + LTrim(Str(Day(oPrintnote.fields("mon_begins").value))) + ", " + LTrim(Str(Year(oPrintnote.fields("mon_begins").value))) + " - " + cmonth(oPrintnote.fields("mon_ending").value)
'        '        vtD = vtD + " - " + cmonth(oPrintnote.fields("mon_ending").value) + " " + LTrim(Str(Day(oPrintnote.fields("mon_ending").value))) + ", " + LTrim(Str(Year(oPrintnote.fields("mon_ending").value)))
'        '@ prow()+2.9,2 say vtD font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '@ prow()+1,2 say trim(oPrintnote.fields("fname").value)+trim(" "+trim(oPrintnote.fields("mname").value))+" "+trim(oPrintnote.fields("lname").value)+",   "+"#"+oPrintnote.fields("clientno").value font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '@ prow()+1,2   say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        If oPrintnote.fields("objno").value = oPrintnote.fields("behavobjno").value Then
'        '  @ prow()+1.6,45 say " Objective #"+trim(ltrim(oPrintnote.fields("objno").value))+" - "+trim(rtrim(oPrintnote.fields("behavtitle").value))+" " font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        Else
'        '  @ prow()+1.6,45 say " Objective #"+trim(ltrim(oPrintnote.fields("objno").value))+" - "+trim(rtrim(oPrintnote.fields("progtitle").value))+" " font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        End If
'        '        nmses = 1
'        '        c_begin = oPrintnote.fields("mon_begins").value
'        '        c_end = oPrintnote.fields("mon_ending").value
'        '        propname = base + LTrim(Str(foolya, 5)) + ".BMP"
'        '        If oPrintnote.fields("objno").value = oPrintnote.fields("behavobjno").value Then
'        '            nmses = 2
'        '  do bmpmaker with propname
'        'else
'        '                grafwin2 = 0
'        '  do snapshot with propname
'        'endif
'        '        foolya = foolya + 1
'        '        If nmses > 1 Then
'        '            fhp = fontmetric(1, "Arial", 12) * 3
'        '            fwp = fontmetric(6, "Arial", 12) * 3
'        '  @ prow()+1.3,2 say propname bitmap size 768/fhp,1888/fwp isometric
'        '  @ prow()+14.2,2   say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '        End If
'        'erase &propname
'        '        If oPrintnote.fields("objno").value <> oPrintnote.fields("behavobjno").value Then
'        '            propname = base + LTrim(Str(foolya, 5)) + ".BMP"
'        '  do allmons with propname
'        '                foolya = foolya + 1
'        '                fhp = fontmetric(1, "Arial", 12) * 3
'        '                fwp = fontmetric(6, "Arial", 12) * 3
'        '  do case
'        '  case oPrintnote.fields("objno").value=oPrintnote.fields("behavobjno").value  and  winsiz>1000
'        '    @ prow()+1,2 say propname bitmap size 479/fhp,1053/fwp isometric
'        '  case oPrintnote.fields("objno").value=oPrintnote.fields("behavobjno").value  and  winsiz>780
'        '    @ prow()+1,2 say propname bitmap size 614/fhp,1348/fwp isometric
'        '                    otherwise()
'        '    @ prow()+1,2 say propname bitmap size 768/fhp,1888/fwp isometric
'        '                    endcase()
'        '  @ prow()+14.2,2 say replicate("_",100) font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
'        '  erase &propname
'        'endif
'    End Sub
'    'Public Function bmpmaker(ByVal fn As String) As Boolean
'    'parameters(fn)
'    '        workobjkey = 0
'    '        workclikey = oPrintnote.fields("client_key").value
'    '        bint = 2
'    '        If VarType(oPrintnote.fields("bhvintrval").value) = "C" Then
'    '  do case
'    '  case oPrintnote.fields("bhvintrval").value="Day"
'    '                bint = 1
'    '  case oPrintnote.fields("bhvintrval").value="Week"
'    '                bint = 2
'    '  case oPrintnote.fields("bhvintrval").value="Month"
'    '                bint = 3
'    '  case oPrintnote.fields("bhvintrval").value="Year"
'    '                bint = 4
'    '  case oPrintnote.fields("bhvintrval").value="Freq."
'    '                bint = 5
'    '                endcase()
'    'endif
'    '        gForm = CreateObject("Form")
'    '        gForm.addobject("graf", "HabGraph")
'    '        gForm.addproperty("closeconnection")
'    '        gForm.graf.graphbegins = oPrintnote.fields("mon_begins").value
'    '        gForm.graf.graphends = oPrintnote.fields("mon_ending").value
'    '        gForm.graf.height = 168
'    '        gForm.graf.width = 504
'    '        gForm.graf.fontsize = 6
'    '        gForm.graf.activetop = 0.07
'    '        gForm.graf.activeleft = 0.07
'    '        gForm.graf.activebot = 0.9
'    '        gForm.graf.activeright = 0.81
'    '        gForm.graf.summaryperiod = bint
'    '        gForm.graf.doqueries = True
'    '        gForm.Visible = True
'    '        nmses = gForm.graf.rowcount
'    '        gForm.graf.File2Write2 = fn
'    '        gForm.graf.init()
'    '        gForm.graf.loadbehaviordata()
'    '        gForm.graf.visible = True
'    '        gForm.graf.refresh()
'    '        gForm.graf.MakeBMP = 1
'    '*gform.graf.rescale
'    '        gForm.graf.destroy()
'    '        gForm.destroy()
'    '        st = time()
'    '        Do While st = time()
'    '            enddo()
'    '            st = time()
'    '            Do While st = time()
'    '                enddo()
'    'End Function
'    Public Function allmons(ByVal fn As String) As Boolean
'        ''parameters(fn)
'        'workobjkey = oPrintnote.fields("obj_key").value
'        'workclikey = oPrintnote.fields("client_key").value
'        'gForm = CreateObject("Form")
'        'gForm.Height = 168
'        'gForm.Width = 504
'        'gForm.addobject("graf", "HabGraph")
'        'gForm.addproperty("closeconnection")
'        'gForm.graf.height = 168
'        'gForm.graf.width = 504
'        'gForm.graf.fontsize = 6
'        'gForm.graf.activetop = 0.07
'        'gForm.graf.activeleft = 0.07
'        'gForm.graf.activebot = 0.9
'        'gForm.graf.activeright = 0.81
'        'If oPrintnote.fields("progstepscount").value > 0 Then
'        '    gForm.graf.minimumtopval = oPrintnote.fields("progstepscount").value
'        'End If
'        'gForm.graf.graphbasezero = oPrintnote.fields("chaintype").value = 1 Or oPrintnote.fields("progmeasur").value = 1
'        'gForm.Visible = True
'        'gForm.graf.loadprognotedata()
'        'gForm.graf.File2Write2 = fn
'        'gForm.graf.init()
'        'gForm.graf.visible = True
'        'gForm.graf.refresh()
'        'gForm.graf.MakeBMP = 1
'        'gForm.graf.destroy()
'        'gForm.destroy()
'        'st = time()
'        'Do While st = time()
'        '    enddo()
'        '    st = time()
'        '    Do While st = time()
'        '        enddo()
'    End Function

'    Public Function snapshot(ByVal fn As String) As Boolean
'        'parameters(fn)
'        'workobjkey = oPrintnote.fields("obj_key").value
'        'workclikey = oPrintnote.fields("client_key").value
'        'gForm = CreateObject("Form")
'        'gForm.Height = 168
'        'gForm.Width = 504
'        'gForm.addobject("graf", "HabGraph")
'        'gForm.addproperty("closeconnection")
'        'gForm.graf.height = 168
'        'gForm.graf.width = 504
'        'gForm.graf.fontsize = 6
'        'gForm.graf.activetop = 0.07
'        'gForm.graf.activeleft = 0.07
'        'gForm.graf.activebot = 0.9
'        'gForm.graf.activeright = 0.81
'        'If oPrintnote.fields("progstepscount").value > 0 Then
'        '    gForm.graf.minimumtopval = oPrintnote.fields("progstepscount").value
'        'End If
'        'gForm.graf.graphbasezero = oPrintnote.fields("chaintype").value = 1 Or oPrintnote.fields("progmeasur").value = 1
'        'gForm.Visible = True
'        'gForm.graf.graphbegins = oPrintnote.fields("mon_begins").value
'        'gForm.graf.graphends = oPrintnote.fields("mon_ending").value
'        'gForm.graf.usebaselin = oPrintnote.fields("usebaselin").value
'        'gForm.graf.usesubtarg = oPrintnote.fields("usesubtarg").value
'        'gForm.graf.basestep = oPrintnote.fields("basestep").value
'        'gForm.graf.subtarstep = oPrintnote.fields("subtarstep").value
'        'gForm.graf.loadsessiondata()
'        'nmses = gForm.graf.rowcount
'        'gForm.graf.File2Write2 = fn
'        'gForm.graf.init()
'        'gForm.graf.visible = True
'        'gForm.graf.refresh()
'        'gForm.graf.MakeBMP = 1
'        'gForm.graf.destroy()
'        'gForm.destroy()
'        'st = time()
'        'Do While st = time()
'        '    enddo()
'        '    st = time()
'        '    Do While st = time()
'        '        enddo()
'        'End Function
'        'Public Function bmpmaker2(ByVal fn As String) As Boolean
'        'parameters(fn)
'    End Function
'End Module
