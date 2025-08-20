Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorImpExp

    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend PatchCount, KeyListCount As Integer
    Friend ImportedOne As Boolean = False
    Friend oConnection As New OdbcConnection(strconn)
    Friend oCmd As OdbcCommand
    Friend Parsers(4) As String
    Friend Document As Xml.XmlDocument
    Friend xmlDoc As New Xml.XmlDocument
    Friend ClientsNode As Xml.XmlNode
    Friend Structure struKeyList
        Friend TabNam As String
        Friend KeyOfTable As String
        Friend OldKey As Integer
        Friend NewKey As Integer
    End Structure
    Friend Structure struKeyStack
        Friend KeyOfTable As String
        Friend NewKey As Integer
        Friend TabNam As String
    End Structure
    Friend Structure struLinks
        Friend TabNam_0 As String
        Friend KeyOfTable_1 As String
        Friend LinkTabNam_2 As String
        Friend KeyofLinkTable_3 As String
        Friend LinkType_4 As String
    End Structure
    Friend Structure struStaff
        Friend LastName As String
        Friend FirstName As String
        Friend MiddleName As String
        Friend Position As String
        Friend NewKey As Integer
        Friend OldKey As Integer
    End Structure
    Friend Structure struFieldList
        Friend TableDotColumnName As String
        Friend TableName As String
        Friend ColumnName As String
        Friend DataType As String
        Friend MaxLength As Integer
    End Structure
    Friend Structure struKeyMap
        Friend KeyOfTable As String
        Friend OldKey As Integer
        Friend NewKey As Integer
        Friend Count As Integer
        Friend TableName As String
    End Structure
    Friend Structure struPatchMePlease
        Friend Ndex As Integer
        Friend OldKey As Integer
        Friend NewKey As Integer
    End Structure
    Friend Structure struReDirects
        Friend KeyOfTable As String
        Friend NewKey As Integer
        Friend KeyStack_KeyOfTable As String
        Friend KeyStack_NewKey As Integer
        Friend LastName As String
        Friend FirstName As String
        Friend MiddleName As String
        Friend Position As String
        Friend KeyStack_TableName As String
        Friend OldKey As Integer
    End Structure
    'Friend SecondaryLinks(26, 5) As String
    Friend SecondaryLinks(26) As struLinks
    'Friend Links(100, 5) As String
    Friend Links(100) As struLinks
    Friend KeyList() As struKeyList
    Friend KeyStack() As struKeyStack
    Friend ExistingStaff() As struStaff
    Friend FieldList() As struFieldList
    Friend PatchMePlease() As struPatchMePlease
    Friend KeyMap() As struKeyMap
    Friend ReDirects() As struReDirects
    Friend SecondaryLinkCount As Integer
    Friend KeyOfTable As String
    Friend DeferredUpdates() As String
    Friend RedirectCount As Integer
    Friend ImpExpConnectionOpen As Boolean = False
    Friend KeyStackDex As Integer

    Friend Sub ActionOnImpExp_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ImpExpCliForm = PPSmain.ImpExp

        With ImpExpCliForm
            'origHeight = .Height
            'origWidth = .Width
            '.Visible = False
            '.origHeight = .ClientSize.Height
            '.origWidth = .ClientSize.Width
            '.Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            '.Width = PPSMainForm.ClientRectangle.Width
            '.Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            '.Left = 0
            'ResizeMe2(ImpExpCliForm)

            .Label1.Text = ""
            .Label1.Refresh()
            If FindCliForm.DataGrid1.CurrentRowIndex > -1 Then 'FindCliForm.gsel1.rowcount < 1 Then
                .RadioButton1.Checked = False
                .RadioButton2.Checked = True
                .Button2.Text = "Export"
                Dim Fname As String = "C:\"
                Fname = Fname + FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(1).trim
                If Not FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(4) Then
                    Fname = Fname + "_" + DatePart(DateInterval.Month, FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(5)).ToString.Trim + "_" + DatePart(DateInterval.Day, FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(5)).ToString.Trim + "_" + DatePart(DateInterval.Year, FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(5)).ToString.Trim 'FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(5).ToString.Trim
                Else
                    Fname = Fname + "_" + DatePart(DateInterval.Month, Now).ToString.Trim + "_" + DatePart(DateInterval.Day, Now).ToString.Trim + "_" + DatePart(DateInterval.Year, Now).ToString.Trim
                End If
                Fname = Fname + ".XML"
                Fname = Fname.Replace(" ", "_")
                'Fname = Fna.Replace("/", "_")
                'Fname = Fna.Replace(":", "_")
                .HTextBox1.Text = Fname
            Else
                .RadioButton1.Checked = True
                .RadioButton2.Checked = False
                .Button2.Text = "Import"
            End If
            'thisform.text2.backcolor = thisform.text2.disabledbackcolor
        End With 'ImpExpCliForm

        PopulateLinkRays()

    End Sub 'ActionOnImpExp_Load

    Friend Sub ActionOnButton2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With ImpExpCliForm
            If .RadioButton1.Checked Then 'thisform.optiongroup1.value = 1 Then
                If isfile(.HTextBox1.Text.Trim) Then
                    xmlimporter()
                    ImportedOne = True
                Else
                    MsgBox("Exported XML file " + .HTextBox1.Text.Trim + " not found ", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End If 'isfile(.HTextBox1.Text.Trim)
            Else
                If .RadioButton2.Checked Then 'thisform.optiongroup1.value = 2 Then
                    xmlexporter()
                End If '.RadioButton2.Checked
            End If '.RadioButton1.Checked 
        End With 'ImpExpCliForm

    End Sub 'ActionOnButton2_Click

    Friend Sub ActionOnButton3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If ImportedOne = True Then
            RebuildAllClient()
        End If 'ImportedOne = True

        ImpExpCliForm.Close()

    End Sub 'ActionOnButton3_Click

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim OpenFileDialog1 As FileDialog
        Dim SaveFileDialog1 As FileDialog

        With ImpExpCliForm
            If .RadioButton1.Checked Then 'thisform.check1.Value = 1 Then
                Try
                    With OpenFileDialog1
                        .Filter = "XML files (*.XML)|*.XML"
                        'setting filters so that Text files and All Files choice appears in the Files of Type box
                        'in the dialog
                        If .ShowDialog() = DialogResult.OK Then
                            'showDialog method makes the dialog box visible at run time
                            ImpExpCliForm.HTextBox1.Text = .FileName
                            'sr = New StreamReader(.OpenFile)
                            ''using streamreader to read the opened text file
                            'RichTextBox1.Text = sr.ReadToEnd()
                            ''displaying text from streamreader in richtextbox
                        End If
                    End With
                Catch es As Exception
                    MessageBox.Show(es.Message)
                    'Finally
                    '    If Not (sr Is Nothing) Then
                    '        sr.Close()
                    '    End If
                End Try
            Else
                '.HTextBox1.Text = .OpenFileDialog1.CheckPathExists 'getdir()
                Try
                    With SaveFileDialog1
                        .FileName = ImpExpCliForm.HTextBox1.Text
                        .Filter = "XML files (*.XML)|*.XML"
                        If .ShowDialog() = DialogResult.OK Then
                            ImpExpCliForm.HTextBox1.Text = .FileName
                            'sw = New StreamWriter(FileName)
                            ''using streamwriter to write text from richtextbox and saving it
                            'sw.Write(RichTextBox1.Text)
                        End If
                    End With
                Catch es As Exception
                    MessageBox.Show(es.Message)
                    'Finally
                    '    If Not (sw Is Nothing) Then
                    '        sw.Close()
                    '    End If
                End Try
            End If
        End With 'ImpExpCliForm

    End Sub 'ActionOnButton1_Click

    Friend Sub ActionOnRadioButton1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With ImpExpCliForm
            If .RadioButton1.Checked Then 'this.Value = 1 Then
                .Button2.Text = "Import"
                .RadioButton2.Checked = False
            Else
                .Button2.Text = "Export"
                .RadioButton2.Checked = True
            End If
        End With 'ImpExpCliForm

    End Sub 'ActionOnRadioButton1_CheckedChanged

    Friend Sub ActionOnRadioButton2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With ImpExpCliForm
            If .RadioButton2.Checked Then 'this.Value = 1 Then
                .Button2.Text = "Export"
                .RadioButton1.Checked = False
            Else
                .Button2.Text = "Import"
                .RadioButton1.Checked = True
            End If
        End With 'ImpExpCliForm

    End Sub 'ActionOnRadioButton2_CheckedChanged
    Private Sub xmlexporter()
        If Not ImpExpConnectionOpen Then
            Try
                oConnection.Open()
                oCmd = oConnection.CreateCommand
                ImpExpConnectionOpen = True
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        End If

        Document = New System.Xml.XmlDocument

        'Parsers(0) = "MSXML4.DOMDocument"
        'Parsers(1) = "MSXML3.DOMDocument"
        'Parsers(2) = "MSXML2.DOMDocument"
        'Parsers(3) = "MSXML.DOMDocument"
        'Parsers(4) = "Microsoft.XMLDOM"
        'Dim GotParser As Boolean = False
        'Dim parserdex As Integer = 0
        'Do While GotParser = False And parserdex < 5
        '   GotParser = False
        '    Document = CreateObject(Parsers(parserdex))
        '    parserdex = parserdex + 1
        'Loop


        'Document.AppendChild(Document.CreateNode("PROCESSINGINSTRUCTION", "xml", ""))
        'ClientsNode = Document.AppendChild(Document.CreateNode("ELEMENT", "CLIENTS", ""))
        'Document.AppendChild(Document.CreateNode(Xml.XmlNodeType.ProcessingInstruction, "xml version =""1.0""", ""))
        ClientsNode = Document.AppendChild(Document.CreateNode(Xml.XmlNodeType.Element, "CLIENTS", ""))
        IterateTable("CLIENTS", " WHERE CLIENT_KEY = " + FindCliForm.dsCli.Tables(0).Rows(Math.Max(0, FindCliForm.DataGrid1.CurrentRowIndex))(10).ToString.Trim, ClientsNode, "CLIENT_KEY")
        Document.Save(ImpExpCliForm.HTextBox1.Text.Trim)
        ImpExpCliForm.Label1.Text = ImpExpCliForm.HTextBox1.Text.Trim + " created "
        ImpExpCliForm.Label1.Refresh()

        oConnection.Close()
        ImpExpConnectionOpen = False
    End Sub
    Private Sub xmlimporter()
        Dim tq As String
        Dim daImptr As New OdbcDataAdapter
        Dim dsImptr As New DataSet
        Dim cmdImptr As OdbcCommand
        KeyStackDex = -1
        If Not ImpExpConnectionOpen Then
            Try
                oConnection.Open()
                cmdImptr = oConnection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        End If

        'erase inscmds.
        'erase allcmds.
        'Parsers(0) = "MSXML4.DOMDocument"
        'Parsers(1) = "MSXML3.DOMDocument"
        'Parsers(2) = "MSXML2.DOMDocument"
        'Parsers(3) = "MSXML.DOMDocument"
        'Parsers(4) = "Microsoft.XMLDOM"
        'Dim GotParser As Boolean = False
        'Dim parserdex As Integer = 0
        'Do While GotParser = False And parserdex < 5
        '    Try
        '        xmlDoc = CreateObject(Parsers(parserdex))
        '        GotParser = True
        '    Catch ex As Exception
        '        MsgBox("Parser #" + parserdex.ToString.Trim + " " + Parsers(parserdex) + " could not be loaded" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.OkOnly)
        '        parserdex = parserdex + 1
        '    End Try

        'Loop

        xmlDoc = New System.Xml.XmlDocument
        'xmlDoc.async = "false"
        xmlDoc.PreserveWhitespace = True

        'xmlDoc = New System.Xml.XmlDocument


        'Try
        xmlDoc.Load(ImpExpCliForm.HTextBox1.Text.Trim)
        'Try
        Dim HaveRows As Boolean = False
        Try
            If FieldList.GetUpperBound(0) >= 0 Then
                HaveRows = True
            End If
        Catch ex As Exception
        End Try
        'if not haverows
        'FieldList.Rank > 0 AndAlso FieldList.GetUpperBound(0) <= 0

        If Not HaveRows Then

            'If FieldList.GetUpperBound(0) <= 0 Then
            'fieldct = oConnection.Execute("SELECT count(COLUMN_NAME) FROM INFORMATION_SCHEMA.COLUMNS")
            ' ''tq = "SELECT count(COLUMN_NAME) FROM INFORMATION_SCHEMA.COLUMNS"
            ' ''Try
            ' ''    cmdImptr.CommandText = tq
            ' ''    daImptr.SelectCommand = cmdImptr
            ' ''    daImptr.Fill(dsImptr, "columncount")
            ' ''Catch ex As Exception
            ' ''    MsgBox("Unable to get column count from INFORMATION_SCHEMA.COLUMNS:  " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            ' ''End Try
            ' ''ReDim FieldList(dsImptr.Tables("columncount").Rows.Count - 1, 2) '[fieldct.fields(0).value,3]
            'fieldl = oConnection.Execute("SELECT lower(rtrim(TABLE_NAME)+'.'+rtrim(COLUMN_NAME)), DATA_TYPE, CHARACTER_MAXIMUM_LENGTH FROM INFORMATION_SCHEMA.COLUMNS")
            tq = "SELECT lower(rtrim(TABLE_NAME)+'.'+rtrim(COLUMN_NAME)), DATA_TYPE, CHARACTER_MAXIMUM_LENGTH,lower(rtrim(TABLE_NAME)),lower(rtrim(COLUMN_NAME)) FROM INFORMATION_SCHEMA.COLUMNS"
            Try
                cmdImptr.CommandText = tq
                daImptr.SelectCommand = cmdImptr
                daImptr.Fill(dsImptr, "columns")
            Catch ex As Exception
                MsgBox("Unable to read column names from INFORMATION_SCHEMA.COLUMNS:  " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Dim fieldex As Integer = 0
            If dsImptr.Tables("columns").Rows.Count > 0 Then
                ReDim FieldList(dsImptr.Tables("columns").Rows.Count - 1)
                For fieldex = 0 To dsImptr.Tables("columns").Rows.Count - 1 'Do While .not.fieldl.eof
                    ImpExpCliForm.Label1.Text = "Building Field List " + fieldex.ToString.Trim
                    ImpExpCliForm.Label1.Refresh()
                    FieldList(fieldex).TableDotColumnName = dsImptr.Tables("columns").Rows(fieldex)(0).ToString.Trim
                    FieldList(fieldex).DataType = dsImptr.Tables("columns").Rows(fieldex)(1).ToString.Trim
                    FieldList(fieldex).MaxLength = IIf(dsImptr.Tables("columns").Rows(fieldex)(2).Equals(System.DBNull.Value), -99, dsImptr.Tables("columns").Rows(fieldex)(2))
                    FieldList(fieldex).TableName = dsImptr.Tables("columns").Rows(fieldex)(3).ToString.Trim
                    FieldList(fieldex).ColumnName = dsImptr.Tables("columns").Rows(fieldex)(4).ToString.Trim
                Next
            End If
            ImpExpCliForm.Label1.Text = "Field List Built"
            ImpExpCliForm.Label1.Refresh()
        End If
        Dim xNode, AllCliNode, OneCliNode As Xml.XmlNode
        For Each xNode In xmlDoc.ChildNodes
            If xNode.Name = "CLIENTS" Then
                AllCliNode = xNode
                For Each OneCliNode In AllCliNode.ChildNodes
                    If OneCliNode.Name = "CLIENTS" Then
                        IterateNode(OneCliNode, "CLIENTS")
                    End If
                Next
            End If
        Next xNode
        Dim ReKeyCount, zpc, zkl As Integer
        ReKeyCount = 0
        'thisform.keylist[thisform.keylistcount,1]=tabnam
        'thisform.keylist[thisform.keylistcount,2]=keyoftable
        'thisform.keylist[thisform.keylistcount,3]=oldkey
        'thisform.keylist[thisform.keylistcount,4]=newkey
        Dim TableRayDex As Integer
        Dim TableFound As Boolean
        Dim FixIt As String
        For zpc = 0 To PatchCount - 1
            If Not KeyList Is Nothing Then
                For zkl = 0 To KeyList.GetUpperBound(0)
                    If KeyList(zkl).TabNam.ToUpper.Trim = SecondaryLinks(PatchMePlease(zpc).Ndex).TabNam_0.ToUpper.Trim And _
                       PatchMePlease(zpc).OldKey = KeyList(zkl).OldKey Then
                        ReKeyCount = ReKeyCount + 1
                        ImpExpCliForm.Label1.Text = "Correcting Secondary Links - " + ReKeyCount.ToString.Trim + " (" + SecondaryLinks(PatchMePlease(zpc).Ndex).LinkTabNam_2.ToUpper.Trim + "." + SecondaryLinks(PatchMePlease(zpc).Ndex).KeyofLinkTable_3.ToUpper.Trim + "}"
                        ImpExpCliForm.Label1.Refresh()
                        'tableraydex=ascan(tablenames,upper(trim(secondarylinks[thisform.patchmeplease[zpc,1],3])))
                        TableFound = False
                        For TableRayDex = 0 To TableNames.GetUpperBound(0)
                            If TableNames(TableRayDex).TableName.ToUpper = SecondaryLinks(PatchMePlease(zpc).Ndex).LinkTabNam_2.ToUpper Then
                                TableFound = True
                                Exit For
                            End If
                        Next
                        If TableFound Then 'tableraydex > 0 Then
                            KeyOfTable = TableNames(TableRayDex).TableKeyName 'tablekeys(TableRayDex) 
                        Else
                            KeyOfTable = SecondaryLinks(PatchMePlease(zpc).Ndex).LinkTabNam_2.ToLower.Trim + "_key"
                        End If
                        FixIt = "UPDATE " + SecondaryLinks(PatchMePlease(zpc).Ndex).LinkTabNam_2.ToUpper.Trim + " SET " + SecondaryLinks(PatchMePlease(zpc).Ndex).KeyofLinkTable_3.ToUpper.Trim + " = " + KeyList(zkl).NewKey.ToString.Trim + " WHERE " + KeyOfTable + " = "
                        FixIt = FixIt + PatchMePlease(zpc).NewKey.ToString.Trim
                        ReDim Preserve DeferredUpdates(DeferredUpdates.GetUpperBound(0) + 1)
                        DeferredUpdates(DeferredUpdates.GetUpperBound(0)) = FixIt
                        Exit For
                    End If
                Next
            End If
        Next
        If RedirectCount > 0 Then
            ImpExpCliForm.Label1.Text = "Reassigning Staff"
            ImpExpCliForm.Label1.Refresh()
            'do form restaff
            Dim ReStaffForm As PPSmain.ReStaff
            ReStaffForm.ShowDialog()
        End If
        ImpExpCliForm.Label1.Text = "Submitting commands to server "
        ImpExpCliForm.Label1.Refresh()
        '  do getconn
        '        With thisform
        '    hlderr=on("error")
        '    on Error wc=strtofile(.deferredupdates[z]+chr(13)+chr(10)+message()+chr(13)+chr(10),"inscmds",1)
        Dim z As Integer
        For z = DeferredUpdates.GetUpperBound(0) To 0 Step -1
            '      wc=strtofile(.deferredupdates[z]+chr(13)+chr(10),"allcmds",1)
            If "" <> DeferredUpdates(z) Then
                ImpExpCliForm.Label1.Text = "Submitting commands to server - " + z.ToString.Trim + " remaining"
                ImpExpCliForm.Label1.Refresh()
                cmdImptr.CommandText = DeferredUpdates(z)
                Try
                    cmdImptr.ExecuteNonQuery()
                Catch ex As Exception
                    'strtofile(.deferredupdates[z]+chr(13)+chr(10)+message()+chr(13)+chr(10),"inscmds",1)
                End Try
            End If
        Next
        '    on Error &hlderr
        '            .deferredupdatecount = 0
        '            endwith()
        ImpExpCliForm.Label1.Text = ImpExpCliForm.HTextBox1.Text.Trim + " imported "
        ImpExpCliForm.Label1.Refresh()
        '            FindCliForm.gsel1.dataload()
        FindCliForm.dsCli.Clear()
        FindCliForm.LoadClients()
        '            FindCliForm.gsel1.list.requery()
        RebuildAllClient()
        rebuildallassess()

        'Catch ex As Exception
        '    MsgBox("OOPS: " + ex.Message)
        'End Try
        'Catch ex As Xml.XmlException
        '    MsgBox("XML Error " + ex.Message + " detected in line " + ex.LineNumber.ToString + ", character " + ex.LinePosition.ToString + " of " + Me.HTextBox1.Text.Trim)
        'End Try

        'do dropconn
        '    xmlDoc = ""
        '    release(xmlDoc)

    End Sub
    Private Sub IterateTable(ByRef tabnm As String, ByRef wherecond As String, ByVal tabnode As Xml.XmlNode, ByRef tabkynm As String)
        'lparameters(tabnm, wherecond, tabnode, tabkynm)
        Dim tq, valstr, parentkeyval, oCli, keyoftable, parentlinkfield, parentkeyname, wclause, staffkeyname As String
        Dim zf, zt, tableraydex, staffkeyval As Integer
        Dim TabGroupNode, CurrNestedNode As Xml.XmlNode
        Dim CurrClientsField As Xml.XmlElement
        Dim isstaff_key As Integer
        'strtofile("IterateTable called with tabnm='" + tabnm + "', Wherecond='" + wherecond + "'" + Chr(13) + Chr(10), "IterateTableCall.log", 1)
        If permitted(tabnm.ToUpper.Trim, "SELECT") Then
            tq = "SELECT * FROM " + tabnm + " " + wherecond
            Dim daCli As New OdbcDataAdapter
            Dim dsCli As New DataSet
            Dim cmdCli As OdbcCommand
            'If Not ImpExpConnectionOpen Then
            Try
                oConnection.Open()
                ImpExpConnectionOpen = True
            Catch ex As Exception
                'MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            Finally
                cmdCli = oConnection.CreateCommand
            End Try
            'End If
            Try
                cmdCli.CommandText = tq
                daCli.SelectCommand = cmdCli
                daCli.Fill(dsCli, tabnm)
            Catch ex As Exception
                MsgBox("Unable to " + tq.Trim + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            parentlinkfield = ""
            If KeyStackDex > 0 Then
                parentlinkfield = KeyStack(KeyStackDex).KeyOfTable
            End If
            If dsCli.Tables(tabnm).Rows.Count > 0 Then
                Dim z As Integer
                For z = 0 To dsCli.Tables(tabnm).Rows.Count - 1 'Do While .not.oCli.Eof
                    ImpExpCliForm.Label1.Text = "Converting table " + tabnm
                    ImpExpCliForm.Label1.Refresh()
                    TabGroupNode = tabnode.AppendChild(Document.CreateNode(Xml.XmlNodeType.Element, tabnm, ""))
                    staffkeyval = 0
                    staffkeyname = "STAFF_KEY"
                    For zf = 0 To dsCli.Tables(tabnm).Columns.Count - 1 'oCli.Fields.Count - 1
                        'If upper(oCli.Fields(zf).name) <> "TIMESTAMP_COLUMN" Then
                        If dsCli.Tables(tabnm).Columns(zf).ColumnName <> "TIMESTAMP_COLUMN" Then
                            CurrClientsField = TabGroupNode.AppendChild(Document.CreateNode(Xml.XmlNodeType.Element, dsCli.Tables(tabnm).Columns(zf).ColumnName, ""))
                            'If dsCli.Tables(tabnm).Columns(zf).DataType = 205 Or _
                            If dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Byte" Or _
                               dsCli.Tables(tabnm).Columns(zf).ColumnName = "einitial" Or _
                               dsCli.Tables(tabnm).Columns(zf).ColumnName = "plansignature" Then
                                If dsCli.Tables(tabnm).Rows(z)(zf).Equals(System.DBNull.Value) Then '(oCli.fields(zf).value) Then
                                    valstr = "0x"
                                Else
                                    'valstr = binarystringtohex(dsCli.Tables(tabnm).Rows(z)(zf))
                                    'Dim outstring As String
                                    valstr = Convert.ToBase64String(dsCli.Tables(tabnm).Rows(z)(zf))

                                End If
                                CurrClientsField.InnerText = valstr
                            ElseIf dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.String" Or _
                                   dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Byte" Then
                                'Dim namspace As Xml.XmlNode = Document.CreateNode(Xml.XmlNodeType.Attribute, "xmlns:dt", ns)
                                'namspace.Value = "urn:schemas-microsoft-com:datatypes"
                                Dim ns As String = tabnode.GetNamespaceOfPrefix("bk")
                                Dim dtty As Xml.XmlNode = Document.CreateNode(Xml.XmlNodeType.Attribute, "dt:dt", ns)
                                dtty.Value = "bin.base64"
                                'CurrClientsField.Attributes.SetNamedItem(namspace)
                                CurrClientsField.Attributes.SetNamedItem(dtty)
                                If dsCli.Tables(tabnm).Rows(z)(zf).Equals(System.DBNull.Value) Then 'isnull(oCli.fields(zf).value) Then
                                    CurrClientsField.InnerText = ""
                                Else
                                    'CurrClientsField.InnerText = binarystringtohex(Convert.ToBase64String(dsCli.Tables(tabnm).Rows(z)(zf)))
                                    Dim byteray As Byte()
                                    byteray = System.Text.Encoding.ASCII.GetBytes(dsCli.Tables(tabnm).Rows(z)(zf))
                                    Dim outstring As String
                                    outstring = Convert.ToBase64String(byteray)
                                    'Dim outArray(dsCli.Tables(tabnm).Rows(z)(zf).length * 4) As Char
                                    'Dim wc As Integer
                                    'outArray = dsCli.Tables(tabnm).Rows(z)(zf).ToString.ToCharArray.ConvertAll(dsCli.Tables(tabnm).Rows(z)(zf).ToString.ToCharArray, System.Converter(Of System.Char, System.Byte))
                                    'wc = Convert.ToBase64CharArray(dsCli.Tables(tabnm).Rows(z)(zf), 0, dsCli.Tables(tabnm).Rows(z)(zf).length, outArray, 0)
                                    ' Dim newStr As String
                                    'For wc = 0 To outArray.GetUpperBound(0)
                                    'newStr = newStr + outArray(wc)
                                    'Next
                                    CurrClientsField.InnerText = outstring
                                End If
                            ElseIf dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Boolean" Then '11 Then
                                CurrClientsField.InnerText = IIf(dsCli.Tables(tabnm).Rows(z)(zf), "1", "0")
                            Else
                                If dsCli.Tables(tabnm).Columns(zf).Equals(System.DBNull.Value) And _
                                   (dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Int16" Or _
                                   dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Int32" Or _
                                   dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Int64" Or _
                                   dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Double" Or _
                                   dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Single" Or _
                                   dsCli.Tables(tabnm).Columns(zf).DataType.ToString = "System.Decimal") Then
                                    CurrClientsField.InnerText = "0"
                                Else
                                    'CurrClientsField.InnerText = dsCli.Tables(tabnm).Columns(zf).ToString 'transform(oCli.Fields(zf).value)
                                    CurrClientsField.InnerText = dsCli.Tables(tabnm).Rows(z)(zf).ToString
                                End If
                                If dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper = tabkynm Then
                                    CurrClientsField.SetAttribute("PrimaryKey", "Yes")
                                    parentkeyval = dsCli.Tables(tabnm).Rows(z)(zf)
                                    parentkeyname = dsCli.Tables(tabnm).Columns(zf).ColumnName
                                Else
                                    isstaff_key = dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "STAFF_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "RESP_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "AUTH_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "WRITER_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "AUTHOR_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "INVEST_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "CONDUCT_KEY" Or _
                                                  dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = "SO_RESP_KEY"
                                    Dim isforeign As Boolean = False
                                    Dim zzz As Integer
                                    'thisform.keystack[thisform.keystackdex,1]=keyoftable
                                    'thisform.keystack[thisform.keystackdex,2]=newkey
                                    'thisform.keystack[thisform.keystackdex,3]=tabnam
                                    If Not KeyStack Is Nothing Then
                                        For zzz = 0 To KeyStack.GetUpperBound(0)
                                            If dsCli.Tables(tabnm).Columns(zf).ColumnName.ToUpper.Trim = KeyStack(zzz).KeyOfTable.ToUpper.Trim Or isstaff_key Then
                                                isforeign = True
                                            End If
                                        Next
                                    End If
                                    If isforeign Or isstaff_key Then
                                        CurrClientsField.SetAttribute("ForeignKey", "Yes")
                                        If isstaff_key Then
                                            staffkeyval = dsCli.Tables(tabnm).Rows(z)(zf)
                                            staffkeyname = dsCli.Tables(tabnm).Columns(zf).ColumnName
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    Next
                    For zt = 0 To Links.GetUpperBound(0) 'linkcount
                        If Links(zt).TabNam_0 = tabnm Then
                            CurrNestedNode = TabGroupNode.AppendChild(Document.CreateElement(Links(zt).LinkTabNam_2))
                            Dim I As Integer
                            Dim GotIT As Boolean = False
                            For I = 0 To TableNames.GetUpperBound(0)
                                If TableNames(I).TableName.ToUpper = Links(zt).LinkTabNam_2 Then
                                    GotIT = True
                                    Exit For
                                End If
                            Next
                            'tableraydex=ascan(tablenames,upper(links[zt,3]))
                            If GotIT Then 'tableraydex > 0 Then
                                keyoftable = TableNames(I).TableKeyName 'tablekeys[tableraydex]
                            Else
                                keyoftable = Links(zt).KeyofLinkTable_3.ToLower '????? memotable.tolower + "_key"
                            End If
                            If KeyStack Is Nothing Then
                                KeyStackDex = 0
                            Else
                                KeyStackDex = KeyStackDex + 1
                            End If
                            ReDim Preserve KeyStack(KeyStackDex)
                            KeyStack(KeyStackDex).KeyOfTable = Links(zt).KeyofLinkTable_3
                            KeyStack(KeyStackDex).NewKey = parentkeyval
                            KeyStack(KeyStackDex).TabNam = Links(zt).LinkTabNam_2
                            If Links(zt).LinkTabNam_2.ToUpper.Trim = "STAFF" Then
                                wclause = " WHERE STAFF_KEY = " + LTrim(Str(staffkeyval))
                            Else
                                If "" = Links(zt).LinkType_4 Then
                                    wclause = " WHERE " + Links(zt).KeyofLinkTable_3 + " = " + parentkeyval.ToString.Trim
                                Else
                                    wclause = " WHERE " + Links(zt).KeyofLinkTable_3 + " = " + parentkeyval.ToString.Trim + " AND " + Links(zt).LinkType_4
                                End If
                            End If
                            If Not wclause.Equals(System.DBNull.Value) Then
                                IterateTable(Links(zt).LinkTabNam_2, wclause, CurrNestedNode, keyoftable)
                            End If
                            KeyStackDex = KeyStackDex - 1
                        End If
                    Next
                    'oCli.MoveNext()
                Next
            End If
        End If
    End Sub
    Private Sub IterateNode(ByRef recnode As Xml.XmlNode, ByRef tabnam As String)
        Dim newkey, insfie, insval, inscmd, keyoftable, nestkey, keyofnestedtable As String
        Dim wkstafflast, wkstafffirst, wkstaffmiddle, wkstaffposition, oGotStaffDup, wkasmname, oGotAsmDup, untext As String
        Dim SkipRow, zl, TableRayDex, WknewKey, FieldDex, NestedTableRayDex, OldKey, zkm, zsl, zk, WkOldKey, NewKeyRow As Integer
        Dim StafNode, oneCliNode As Xml.XmlNode
        Dim AlreadyGotNestKey, FoundIt, ReMap, ReDirect, IgnoreBlank, GoBackUpOne, isLink, GotIt, HaveField, FoundKeyMap, isStaffKey, isSecondary, DoKeySubst As Boolean
        Dim SkipIt, Spotted As Boolean
        For TableRayDex = 0 To TableNames.GetUpperBound(0)
            If tabnam.ToUpper.Trim = TableNames(TableRayDex).TableName.ToUpper.Trim Then
                FoundIt = True
                Exit For
            End If
        Next
        'tableraydex = ascan(TableNames, upper(tabnam))
        If FoundIt Then 'tableraydex > 0 Then
            keyoftable = TableNames(TableRayDex).TableKeyName
        Else
            keyoftable = tabnam.ToLower.Trim + "_key"
        End If
        OldKey = -1
        GoBackUpOne = False
        If KeyStackDex >= 0 Then
            newkey = KeyStack(KeyStackDex).NewKey
        Else
            newkey = 0
        End If
        If Not (recnode.HasChildNodes And recnode.ChildNodes(0).Name = recnode.Name) Then
            AlreadyGotNestKey = KeyStackDex >= 0 AndAlso KeyStack(KeyStackDex).KeyOfTable = keyoftable
            If Not AlreadyGotNestKey Then
                newkey = GetaKey(tabnam)
                If KeyStack Is Nothing Then
                    KeyStackDex = 0
                Else
                    KeyStackDex = KeyStackDex + 1
                End If
                ReDim Preserve KeyStack(KeyStackDex)
                KeyStack(KeyStackDex).KeyOfTable = keyoftable
                KeyStack(KeyStackDex).NewKey = newkey
                KeyStack(KeyStackDex).TabNam = tabnam
                GoBackUpOne = True
            End If
        End If
        insfie = ""
        insval = ""
        ReMap = False
        ReDirect = False
        IgnoreBlank = False
        If (recnode.Name = "GRANTS") Then
            IgnoreBlank = True
        End If
        If (recnode.Name = "STAFF" Or recnode.Name = "ASSESSMENTS") Then
            If Not (recnode.HasChildNodes And recnode.FirstChild.Name = recnode.Name) Then
                If recnode.Name = "STAFF" Then
                    For Each StafNode In recnode.ChildNodes
                        If StafNode.Name.ToLower = "llast" Then
                            wkstafflast = StafNode.Value 'StafNode.nodeTypedValue
                        End If
                        If StafNode.Name.ToLower = "ffirst" Then
                            wkstafffirst = StafNode.Value 'StafNode.nodeTypedValue
                        End If
                        If StafNode.Name.ToLower = "middle" Then
                            wkstaffmiddle = StafNode.Value 'StafNode.nodeTypedValue
                        End If
                        If StafNode.Name.ToLower = "positionn" Then
                            wkstaffposition = StafNode.Value 'StafNode.nodeTypedValue
                        End If
                        If StafNode.Name.ToLower = "staff_key" Then
                            WkOldKey = StafNode.Value 'Val(StafNode.nodeTypedValue)
                        End If
                    Next
                    If "" = Trim(wkstafflast) Then
                        IgnoreBlank = True
                    Else
                        If Not ImpExpConnectionOpen Then
                            Try
                                oConnection.Open()
                                oCmd = oConnection.CreateCommand
                                ImpExpConnectionOpen = True
                            Catch ex As Exception
                                MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                            End Try
                        End If
                        Dim daStaff As New OdbcDataAdapter
                        Dim dsStaff As New DataSet
                        Dim cmdStaff As OdbcCommand
                        Dim tq As String = "SELECT STAFF_KEY FROM STAFF WHERE LLAST='" + wkstafflast.Replace("'", "''") + "' AND FFIRST='" + wkstafffirst.Replace("'", "''") + "' AND MIDDLE='" + wkstaffmiddle.Replace("'", "''") + "' AND POSITIONN='" + wkstaffposition.Replace("'", "''") + "'"
                        Try
                            cmdStaff.CommandText = tq
                            daStaff.SelectCommand = cmdStaff
                            daStaff.Fill(dsStaff, "staff")
                        Catch ex As Exception

                        End Try
                        GotIt = dsStaff.Tables(0).Rows.Count > 0 'Not oGotStaffDup.eof
                        If Not GotIt Then
                            Dim z As Integer
                            For z = 0 To ExistingStaff.GetUpperBound(0) 'ExistingStaffCount
                                If ExistingStaff(z).LastName = wkstafflast And _
                                   ExistingStaff(z).FirstName = wkstafffirst And _
                                   ExistingStaff(z).MiddleName = wkstaffmiddle And _
                                   ExistingStaff(z).Position = wkstaffposition Then
                                    GotIt = True
                                    WknewKey = ExistingStaff(z).NewKey
                                    Exit For
                                End If
                            Next
                        End If
                        If Not GotIt Then
                            ReDirect = True
                        Else
                            If dsStaff.Tables(0).Rows.Count > 0 Then 'Not oGotStaffDup.eof Then
                                WknewKey = dsStaff.Tables(0).Rows(0)(0) 'oGotStaffDup.Fields("STAFF_KEY").value
                                ReMap = True
                            Else
                                ReDirect = True
                            End If
                            Dim z, WknewKeyRow As Integer
                            WknewKeyRow = -1
                            For z = 0 To ExistingStaff.GetUpperBound(0)
                                If ExistingStaff(z).NewKey = WknewKey Then
                                    Exit For
                                End If
                            Next
                            'wknewkeyrow = ascan(thisform.existingstaff, wknewkey, 2, -1, 2, 8)
                            If WknewKeyRow = -1 Then
                                If ExistingStaff Is Nothing Then
                                    ReDim ExistingStaff(0)
                                Else
                                    ReDim Preserve ExistingStaff(ExistingStaff.GetUpperBound(0) + 1)
                                End If
                                'ReDim Preserve ExistingStaff(IIf(ExistingStaff Is Nothing, 0, ExistingStaff.GetUpperBound(0) + 1))
                                ExistingStaff(ExistingStaff.GetUpperBound(0)).OldKey = WkOldKey
                                ExistingStaff(ExistingStaff.GetUpperBound(0)).NewKey = WknewKey
                                ExistingStaff(ExistingStaff.GetUpperBound(0)).LastName = wkstafflast
                                ExistingStaff(ExistingStaff.GetUpperBound(0)).FirstName = wkstafffirst
                                ExistingStaff(ExistingStaff.GetUpperBound(0)).MiddleName = wkstaffmiddle
                                ExistingStaff(ExistingStaff.GetUpperBound(0)).Position = wkstaffposition
                            End If
                        End If
                    End If
                Else
                    For Each StafNode In recnode.ChildNodes
                        If StafNode.Name.ToLower = "title" Then
                            wkasmname = StafNode.Value
                        End If
                        If StafNode.Name.ToLower = "assessment_key" Then
                            WkOldKey = StafNode.Value
                        End If
                    Next
                    If Not ImpExpConnectionOpen Then
                        Try
                            oConnection.Open()
                            oCmd = oConnection.CreateCommand
                            ImpExpConnectionOpen = True
                        Catch ex As Exception
                            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                        End Try
                    End If
                    Dim daGotAsmDup As New OdbcDataAdapter
                    Dim dsGotAsmDup As New DataSet
                    Dim cmdGotAsmDup As OdbcCommand
                    Dim tq As String = "SELECT ASSESSMENT_KEY FROM ASSESSMENTS WHERE TITLE='" + wkasmname + "'"
                    Try
                        cmdGotAsmDup.CommandText = tq
                        daGotAsmDup.SelectCommand = cmdGotAsmDup
                        daGotAsmDup.Fill(dsGotAsmDup, "GotAsmDup")
                    Catch ex As Exception

                    End Try
                    If dsGotAsmDup.Tables(0).Rows.Count > 0 Then
                        WknewKey = dsGotAsmDup.Tables(0).Rows(0)(0) '.Fields("ASSESSMENT_KEY").value
                        ReMap = True
                    End If
                End If
            End If
        End If
        If Not (ReMap Or ReDirect Or IgnoreBlank) Then
            For Each oneCliNode In recnode.ChildNodes
                If oneCliNode.HasChildNodes AndAlso oneCliNode.FirstChild.Name <> "#text" Then
                    'nestedtableraydex = ascan(TableNames, upper(oneCliNode.nodeName))
                    Dim z As Integer
                    NestedTableRayDex = -1
                    For z = 0 To TableNames.GetUpperBound(0)
                        If TableNames(z).TableName = oneCliNode.Name.ToUpper Then
                            NestedTableRayDex = z
                            Exit For
                        End If
                    Next
                    If NestedTableRayDex > 0 Then
                        keyofnestedtable = TableNames(NestedTableRayDex).TableKeyName
                    Else
                        keyofnestedtable = oneCliNode.Name.ToLower + "_key"
                    End If
                    'wc = strtofile("Calling Iterate Node for " + oneCliNode.nodeName + Chr(13) + Chr(10), "allcmds", 1)
                    'For zdump = 1 To thisform.keystackdex
                    '    wc = strtofile("Keystack(" + LTrim(Str(zdump)) + "): " + thisform.keystack(zdump, 1) + ", " + LTrim(Str(thisform.keystack(zdump, 2))) + Chr(13) + Chr(10), "allcmds", 1)
                    'Next
                    IterateNode(oneCliNode, oneCliNode.Name)
                Else
                    '* tablename is not a field
                    Dim z As Integer
                    Dim ht As Boolean = False
                    For z = 0 To TableNames.GetUpperBound(0)
                        If TableNames(z).TableName = oneCliNode.Name.ToUpper Then
                            ht = True
                            Exit For
                        End If
                    Next
                    If Not ht Then 'ascan(TableNames, upper(oneCliNode.nodeName), 1, -1, 1, 15) = 0 Then
                        If Not (oneCliNode.Attributes.ItemOf("PrimaryKey") Is Nothing) Then '"Yes" Then
                            OldKey = oneCliNode.Value 'Val(ALLTRIM(oneCliNode.nodeTypedValue))
                            'If keylistalloclen <= thisform.keylistcount Then
                            '    ReDim KeyList(thisform.keylistalloclen + 500, 4)
                            '    thisform.keylistalloclen = thisform.keylistalloclen + 500
                            'End If
                            'FieldList.Rank > 0 AndAlso FieldList.GetUpperBound(0) <= 0

                            If KeyList Is Nothing Then
                                ReDim KeyList(0)
                            Else
                                ReDim Preserve KeyList(KeyList.GetUpperBound(0) + 1)
                            End If
                            'ReDim Preserve KeyList(IIf(KeyList Is Nothing, 0, KeyList.GetUpperBound(0) + 1))
                            'thisform.keylistcount = thisform.keylistcount + 1
                            KeyList(KeyList.GetUpperBound(0)).TabNam = tabnam
                            KeyList(KeyList.GetUpperBound(0)).KeyOfTable = keyoftable
                            KeyList(KeyList.GetUpperBound(0)).OldKey = OldKey
                            KeyList(KeyList.GetUpperBound(0)).NewKey = newkey
                        Else
                            'FieldDex = ascan(FieldList, Trim(lower(tabnam)) + "." + Trim(lower(oneCliNode.nodeName)), 1, -1, 1, 15)
                            FieldDex = -1
                            If Not FieldList Is Nothing Then
                                For z = 0 To FieldList.GetUpperBound(0)
                                    If FieldList(z).TableDotColumnName.ToLower = tabnam.ToLower.Trim + "." + oneCliNode.Name.ToLower.Trim Then
                                        FieldDex = z
                                        Exit For
                                    End If
                                Next
                            End If
                            HaveField = FieldDex > 0
                            If HaveField And (oneCliNode.Attributes.ItemOf("ForeignKey") Is Nothing) Then 'isnull(oneCliNode.GetAttribute("ForeignKey")) Then
                                'If oneCliNode.Attributes( = "bin.base64" Then
                                If Not (oneCliNode.Attributes.ItemOf("dt:dt") Is Nothing) Then
                                    If oneCliNode.InnerText Is Nothing Then
                                        untext = ""
                                    Else
                                        'need to convert base64 to ASCII
                                        Dim byteray As Byte()
                                        byteray = Convert.FromBase64String(oneCliNode.InnerText)
                                        untext = System.Text.Encoding.ASCII.GetString(byteray)
                                    End If
                                Else
                                    untext = IIf(oneCliNode.InnerText Is Nothing, "", oneCliNode.InnerText)
                                End If
                                If untext Is Nothing Then '.Equals(System.DBNull.Value) Then
                                    untext = ""
                                End If
                                If FieldList(FieldDex).DataType = "char" AndAlso untext.Length > FieldList(FieldDex).MaxLength Then
                                    untext = untext.Substring(0, FieldList(FieldDex).MaxLength)
                                End If
                                untext = untext.Replace("'", "''")
                                '* if this is a secondary link, search the keymap for a replacement key
                                If oneCliNode.Name.IndexOf("_Key") > 0 Then 'upper(Right(Trim(oneCliNode.nodeName), 4)) = "_KEY" Then
                                    isSecondary = False
                                    For zsl = 1 To SecondaryLinkCount
                                        If SecondaryLinks(zsl).KeyofLinkTable_3 = oneCliNode.Name.ToUpper.Trim Then
                                            isSecondary = True
                                            Exit For
                                        End If
                                    Next
                                    If isSecondary Then
                                        FoundKeyMap = False
                                        For zkm = 0 To KeyMap.GetUpperBound(0)
                                            If KeyMap(zkm).KeyOfTable.ToUpper.Trim = SecondaryLinks(zsl).KeyOfTable_1.ToUpper.Trim And _
                                               KeyMap(zkm).OldKey = oneCliNode.Value Then 'Val(ALLTRIM(oneCliNode.nodeTypedValue)) Then
                                                untext = KeyMap(zkm).NewKey.ToString.Trim
                                                FoundKeyMap = True
                                                Exit For
                                            End If
                                        Next
                                        If Not FoundKeyMap Then
                                            ' ''If thisform.patchalloclen <= thisform.patchcount Then
                                            ' ''    ReDim PatchMePlease(thisform.patchalloclen + 500, 3)
                                            ' ''    thisform.patchalloclen = thisform.patchalloclen + 500
                                            ' ''End If
                                            ReDim PatchMePlease(IIf(PatchMePlease Is Nothing, 0, PatchMePlease.GetUpperBound(0) + 1))
                                            'thisform.patchcount = thisform.patchcount + 1
                                            PatchMePlease(PatchMePlease.GetUpperBound(0)).Ndex = zsl
                                            PatchMePlease(PatchMePlease.GetUpperBound(0)).OldKey = oneCliNode.Value
                                            PatchMePlease(PatchMePlease.GetUpperBound(0)).NewKey = newkey
                                        End If
                                    Else
                                    End If
                                End If
                                insfie = insfie + ", " + oneCliNode.Name
                                If "" = untext And oneCliNode.Name.ToLower.IndexOf("reviewsignature") > 0 Then
                                    untext = "0x"
                                End If
                                If untext = "0x" And _
                                   Not oneCliNode.Name.ToLower.Trim = "notesignature" And _
                                   Not oneCliNode.Name.ToLower.Trim = "reviewsignature" Then
                                    insval = insval + ", " + untext
                                Else
                                    If oneCliNode.Name.ToLower.Trim = "picture" Or _
                                       oneCliNode.Name.ToLower.Trim = "review" Then
                                        'oneCliNode.Name.ToLower.Trim = "notesignature" Or _
                                        'oneCliNode.Name.ToLower.Trim = "reviewsignature" Then
                                        insval = insval + ", " + untext
                                    Else
                                        insval = insval + ", " + "'" + untext + "'"
                                    End If
                                End If
                            Else
                                isStaffKey = oneCliNode.Name.ToUpper = "STAFF_KEY" Or _
                                              oneCliNode.Name.ToUpper = "RESP_KEY" Or _
                                              oneCliNode.Name.ToUpper = "AUTH_KEY" Or _
                                              oneCliNode.Name.ToUpper = "WRITER_KEY" Or _
                                              oneCliNode.Name.ToUpper = "AUTHOR_KEY" Or _
                                              oneCliNode.Name.ToUpper = "INVEST_KEY" Or _
                                              oneCliNode.Name.ToUpper = "CONDUCT_KEY" Or _
                                              oneCliNode.Name.ToUpper = "SO_RESP_KEY"
                                If isStaffKey Then
                                    insfie = insfie + ", " + oneCliNode.Name
                                    untext = oneCliNode.InnerText
                                    untext = "0"
                                    'NewKeyRow = ascan(thisform.existingstaff, Val(untext), 1, -1, 1, 8)
                                    NewKeyRow = -9
                                    If Not ExistingStaff Is Nothing Then
                                        For z = 0 To ExistingStaff.GetUpperBound(0)
                                            If ExistingStaff(z).OldKey.ToString.Trim = untext Then
                                                NewKeyRow = z
                                                Exit For
                                            End If
                                        Next
                                    Else
                                        ReDim ExistingStaff(0)
                                        NewKeyRow = -1
                                    End If
                                    If NewKeyRow >= 0 Then
                                        untext = ExistingStaff(NewKeyRow).NewKey.ToString.Trim
                                    Else
                                        If NewKeyRow = -1 Then
                                            NewKeyRow = 0
                                        Else
                                            NewKeyRow = ExistingStaff.GetUpperBound(0) + 1
                                            ReDim Preserve ExistingStaff(NewKeyRow)
                                        End If
                                        ExistingStaff(NewKeyRow).OldKey = WkOldKey
                                        ExistingStaff(NewKeyRow).NewKey = WknewKey
                                        ExistingStaff(NewKeyRow).LastName = wkstafflast
                                        ExistingStaff(NewKeyRow).FirstName = wkstafffirst
                                        ExistingStaff(NewKeyRow).MiddleName = wkstaffmiddle
                                        ExistingStaff(NewKeyRow).Position = wkstaffposition

                                    End If
                                    insval = insval + ", " + untext
                                Else
                                    If (oneCliNode.Attributes.ItemOf("ForeignKey") Is Nothing) Then 'isStaffKey Then 'oneCliNode.Attributes("ForeignKey") = "Yes" Then
                                        insfie = insfie + ", " + oneCliNode.Name
                                        isLink = False
                                        For zl = 1 To Links.GetUpperBound(0) 'linkcount
                                            If Links(zl).LinkTabNam_2 = oneCliNode.Name.ToUpper.Trim Then
                                                isSecondary = True
                                                Exit For
                                            End If
                                        Next
                                        If isSecondary Then
                                            'untext = KeyStack(KeyStackDex - 1).NewKey.ToString.Trim
                                            untext = KeyStack(KeyStackDex).NewKey.ToString.Trim
                                        Else
                                            untext = oneCliNode.InnerText
                                        End If
                                        Spotted = False
                                        For zk = 0 To KeyStack.GetUpperBound(0)
                                            If KeyStack(zk).KeyOfTable.ToUpper.Trim = oneCliNode.Name.ToUpper.Trim Then
                                                insval = insval + ", " + KeyStack(zk).NewKey.ToString.Trim
                                                Spotted = True
                                                Exit For
                                            End If
                                        Next
                                        If Not Spotted Then
                                            insval = insval + ", " + untext
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next
        End If
        If "" <> insfie Or ReMap Or ReDirect Then
            For zk = 0 To KeyStack.GetUpperBound(0)
                Dim u As Integer
                'dokeysubst = ascan(FieldList, lower(Trim(tabnam) + "." + Trim(thisform.keystack(zk, 1)))) > 0
                DoKeySubst = False
                If Not FieldList Is Nothing Then
                    For u = 0 To FieldList.GetUpperBound(0)
                        If FieldList(u).TableDotColumnName.ToLower.Trim = tabnam.ToLower.Trim + "." + KeyStack(zk).KeyOfTable.ToLower.Trim Then
                            DoKeySubst = True
                            Exit For
                        End If
                    Next
                End If
                If DoKeySubst And Not KeyStack(zk).KeyOfTable.Trim.IndexOf(insfie) > 0 Then 'upper(trim(thisform.keystack(zk,1)))$upper(insfie)
                    insfie = insfie + ", " + KeyStack(zk).KeyOfTable
                    isStaffKey = KeyStack(zk).KeyOfTable = "STAFF_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "RESP_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "AUTH_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "WRITER_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "AUTHOR_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "INVEST_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "CONDUCT_KEY" Or _
                                 KeyStack(zk).KeyOfTable = "SO_RESP_KEY"
                    If isStaffKey And ReMap Then
                        'NewKeyRow = ascan(thisform.existingstaff, thisform.keystack(zk, 2), 1, -1, 1, 8)
                        NewKeyRow = -9
                        For u = 0 To ExistingStaff.GetUpperBound(0)
                            If ExistingStaff(u).NewKey = KeyStack(zk).NewKey Then
                                NewKeyRow = u
                                Exit For
                            End If
                        Next
                        If NewKeyRow > 0 Then
                            newkey = ExistingStaff(NewKeyRow).NewKey
                        Else
                            newkey = 0
                        End If
                        insval = insval + ", " + newkey.ToString.Trim
                    Else
                        insval = insval + ", " + KeyStack(zk).NewKey.ToString.Trim
                    End If
                End If
            Next
            '* check to see if record already in keymap
            If KeyStack.GetUpperBound(0) > 0 Then
                KeyStack(KeyStack.GetUpperBound(0)).NewKey = newkey '????????
            End If
            SkipRow = 0
            SkipIt = False
            If Not KeyMap Is Nothing Then
                For zkm = 1 To KeyMap.GetUpperBound(0)
                    If KeyMap(zkm).TableName = tabnam And KeyMap(zkm).OldKey = OldKey Then
                        SkipIt = True
                        SkipRow = zkm
                        Exit For
                    End If
                Next
            End If
            If ReMap Then
                'If thisform.keymapalloclen <= thisform.keymapcount Then
                '    ReDim KeyMap(thisform.keymapalloclen + 500, 4)
                '    thisform.keymapalloclen = thisform.keymapalloclen + 500
                'End If
                'thisform.keymapcount = thisform.keymapcount + 1
                If KeyMap Is Nothing Then
                    ReDim KeyMap(0)
                Else
                    ReDim Preserve KeyMap(KeyMap.GetUpperBound(0) + 1)
                End If
                'ReDim Preserve KeyMap(IIf(KeyMap Is Nothing, 0, KeyMap.GetUpperBound(0) + 1))
                KeyMap(KeyMap.GetUpperBound(0)).KeyOfTable = keyoftable
                KeyMap(KeyMap.GetUpperBound(0)).OldKey = WkOldKey
                KeyMap(KeyMap.GetUpperBound(0)).NewKey = WknewKey
                KeyMap(KeyMap.GetUpperBound(0)).Count = 0
            ElseIf SkipIt Then
                With Me
                    '.deferredupdatecount = .deferredupdatecount + 1
                    ReDim Preserve DeferredUpdates(DeferredUpdates.GetUpperBound(0) + 1)
                    DeferredUpdates(DeferredUpdates.GetUpperBound(0)) = DeferredUpdates(KeyMap(SkipRow).Count)
                    DeferredUpdates(KeyMap(SkipRow).Count) = ""
                    KeyMap(SkipRow).Count = DeferredUpdates(DeferredUpdates.GetUpperBound(0))
                End With
            Else
                '* generate a keymap row for the new key
                'If thisform.keymapalloclen <= thisform.keymapcount Then
                '    ReDim KeyMap(thisform.keymapalloclen + 500, 4)
                '    thisform.keymapalloclen = thisform.keymapalloclen + 500
                'End If
                If KeyMap Is Nothing Then
                    ReDim KeyMap(0)
                Else
                    ReDim Preserve KeyMap(KeyMap.GetUpperBound(0) + 1)
                End If
                'ReDim Preserve KeyMap(IIf(KeyMap Is Nothing, 0, KeyMap.GetUpperBound(0) + 1))
                'thisform.keymapcount = thisform.keymapcount + 1
                If Not ReDirect Then
                    ImpExpCliForm.Label1.Text = "Inserting " + tabnam + " record, key = " + LTrim(Str(newkey))
                    ImpExpCliForm.Label1.Refresh()
                    inscmd = "INSERT " + tabnam + " (" + insfie.Substring(2, insfie.Length - 2) + ") VALUES (" + insval.Substring(2, insval.Length - 2) + ")"
                    If DeferredUpdates Is Nothing Then
                        ReDim Preserve DeferredUpdates(0)
                    Else
                        ReDim Preserve DeferredUpdates(DeferredUpdates.GetUpperBound(0) + 1)
                    End If
                    DeferredUpdates(DeferredUpdates.GetUpperBound(0)) = inscmd
                End If
                KeyMap(KeyMap.GetUpperBound(0)).KeyOfTable = keyoftable
                KeyMap(KeyMap.GetUpperBound(0)).OldKey = OldKey
                KeyMap(KeyMap.GetUpperBound(0)).NewKey = newkey
                If DeferredUpdates Is Nothing Then
                    KeyMap(KeyMap.GetUpperBound(0)).Count = 0
                Else
                    KeyMap(KeyMap.GetUpperBound(0)).Count = DeferredUpdates.GetUpperBound(0)
                End If
                If ReDirect Then
                    'thisform.redirectcount = thisform.redirectcount + 1
                    If ReDirects Is Nothing Then
                        ReDim ReDirects(0)
                    Else
                        ReDim Preserve ReDirects(ReDirects.GetUpperBound(0) + 1)
                    End If
                    'ReDim Preserve ReDirects(IIf(ReDirects Is Nothing, 0, ReDirects.GetUpperBound(0) + 1))
                    ReDirects(ReDirects.GetUpperBound(0)).KeyOfTable = keyoftable
                    ReDirects(ReDirects.GetUpperBound(0)).NewKey = newkey
                    ReDirects(ReDirects.GetUpperBound(0)).KeyStack_KeyOfTable = KeyStack(KeyStack.GetUpperBound(0)).KeyOfTable
                    ReDirects(ReDirects.GetUpperBound(0)).KeyStack_NewKey = KeyStack(KeyStack.GetUpperBound(0)).NewKey
                    ReDirects(ReDirects.GetUpperBound(0)).LastName = wkstafflast
                    ReDirects(ReDirects.GetUpperBound(0)).FirstName = wkstafffirst
                    ReDirects(ReDirects.GetUpperBound(0)).MiddleName = wkstaffmiddle
                    ReDirects(ReDirects.GetUpperBound(0)).Position = wkstaffposition
                    ReDirects(ReDirects.GetUpperBound(0)).KeyStack_TableName = KeyStack(KeyStack.GetUpperBound(0)).TabNam
                    ReDirects(ReDirects.GetUpperBound(0)).OldKey = WkOldKey
                End If
            End If
        End If
        If GoBackUpOne = True Then
            KeyStackDex = KeyStackDex - 1
        End If

    End Sub



    Private Sub PopulateLinkRays()
        Dim I As Integer
        For I = 0 To SecondaryLinks.GetUpperBound(0)
            SecondaryLinks(I).TabNam_0 = ""
            SecondaryLinks(I).KeyOfTable_1 = ""
            SecondaryLinks(I).LinkTabNam_2 = ""
            SecondaryLinks(I).KeyofLinkTable_3 = ""
            SecondaryLinks(I).LinkType_4 = ""
        Next
        For I = 0 To Links.GetUpperBound(0)
            Links(I).TabNam_0 = ""
            Links(I).KeyOfTable_1 = ""
            Links(I).LinkTabNam_2 = ""
            Links(I).KeyofLinkTable_3 = ""
            Links(I).LinkType_4 = ""
        Next
        SecondaryLinks(0).TabNam_0 = "OBJECTIV"
        SecondaryLinks(0).KeyOfTable_1 = "OBJ_KEY"
        SecondaryLinks(0).LinkTabNam_2 = "RECOMMENDATIONS"
        SecondaryLinks(0).KeyofLinkTable_3 = "TOBJ_KEY"
        SecondaryLinks(1).TabNam_0 = "SERVOBJ"
        SecondaryLinks(1).KeyOfTable_1 = "SERVOBJ_KEY"
        SecondaryLinks(1).LinkTabNam_2 = "RECOMMENDATIONS"
        SecondaryLinks(1).KeyofLinkTable_3 = "SOBJ_KEY"
        SecondaryLinks(2).TabNam_0 = "ASSISDEV"
        SecondaryLinks(2).KeyOfTable_1 = "ASSISDEV_KEY"
        SecondaryLinks(2).LinkTabNam_2 = "RECOMMENDATIONS"
        SecondaryLinks(2).KeyofLinkTable_3 = "ASSISDEV_KEY"
        SecondaryLinks(3).TabNam_0 = "BEHAVIOR"
        SecondaryLinks(3).KeyOfTable_1 = "BEHAVIOR_KEY"
        SecondaryLinks(3).LinkTabNam_2 = "AI"
        SecondaryLinks(3).KeyofLinkTable_3 = "BEHAVIOR_KEY"
        SecondaryLinks(4).TabNam_0 = "CONTACTS"
        SecondaryLinks(4).KeyOfTable_1 = "CONTAC_KEY"
        SecondaryLinks(4).LinkTabNam_2 = "ACCOUNTS"
        SecondaryLinks(4).KeyofLinkTable_3 = "CONTAC_KEY"
        SecondaryLinks(5).TabNam_0 = "ASSESS_SECTION"
        SecondaryLinks(5).KeyOfTable_1 = "SECTION_KEY"
        SecondaryLinks(5).LinkTabNam_2 = "ASSESSMENT_SECTION_DONE"
        SecondaryLinks(5).KeyofLinkTable_3 = "SECTION_KEY"
        SecondaryLinks(6).TabNam_0 = "ASSESSQUES"
        SecondaryLinks(6).KeyOfTable_1 = "QUEST_KEY"
        SecondaryLinks(6).LinkTabNam_2 = "ASSESSMENT_ANSWERS"
        SecondaryLinks(6).KeyofLinkTable_3 = "QUEST_KEY"
        SecondaryLinks(7).TabNam_0 = "BREPLACEPLAN"
        SecondaryLinks(7).KeyOfTable_1 = "BREPLPLN_KEY"
        SecondaryLinks(7).LinkTabNam_2 = "BEHAVIOR"
        SecondaryLinks(7).KeyofLinkTable_3 = "BREPLPLN_KEY"
        SecondaryLinks(8).TabNam_0 = "BTARGETS"
        SecondaryLinks(8).KeyOfTable_1 = "BTARGET_KEY"
        SecondaryLinks(8).LinkTabNam_2 = "BEHAVIOR"
        SecondaryLinks(8).KeyofLinkTable_3 = "BTARGET_KEY"
        SecondaryLinks(9).TabNam_0 = "HYPOTHES"
        SecondaryLinks(9).KeyOfTable_1 = "HYPOTHES_KEY"
        SecondaryLinks(9).LinkTabNam_2 = "BTARGETS"
        SecondaryLinks(9).KeyofLinkTable_3 = "HYPOTHES_KEY"
        SecondaryLinks(10).TabNam_0 = "SERVOBJ"
        SecondaryLinks(10).KeyOfTable_1 = "SERVOBJ_KEY"
        SecondaryLinks(10).LinkTabNam_2 = "CAREPLANINTERVENTIONS"
        SecondaryLinks(10).KeyofLinkTable_3 = "OBJ_KEY"
        SecondaryLinks(10).LinkType_4 = "CAREPLANINTERVENTIONS.LINKTYPE='SO'"
        SecondaryLinks(11).TabNam_0 = "OBJECTIV"
        SecondaryLinks(11).KeyOfTable_1 = "OBJ_KEY"
        SecondaryLinks(11).LinkTabNam_2 = "CAREPLANINTERVENTIONS"
        SecondaryLinks(11).KeyofLinkTable_3 = "OBJ_KEY"
        SecondaryLinks(11).LinkType_4 = "CAREPLANINTERVENTIONS.LINKTYPE='TO'"
        SecondaryLinks(12).TabNam_0 = "ASSISDEV"
        SecondaryLinks(12).KeyOfTable_1 = "ASSISDEV_KEY"
        SecondaryLinks(12).LinkTabNam_2 = "CAREPLANINTERVENTIONS"
        SecondaryLinks(12).KeyofLinkTable_3 = "OBJ_KEY"
        SecondaryLinks(12).LinkType_4 = "CAREPLANINTERVENTIONS.LINKTYPE='AD'"
        SecondaryLinks(13).TabNam_0 = "MEDS"
        SecondaryLinks(13).KeyOfTable_1 = "MEDS_KEY"
        SecondaryLinks(13).LinkTabNam_2 = "CAREPLANINTERVENTIONS"
        SecondaryLinks(13).KeyofLinkTable_3 = "OBJ_KEY"
        SecondaryLinks(13).LinkType_4 = "CAREPLANINTERVENTIONS.LINKTYPE='Rx'"
        SecondaryLinks(14).TabNam_0 = "ASSESSMENT_SECTION_DONE"
        SecondaryLinks(14).KeyOfTable_1 = "ASECTION_KEY"
        SecondaryLinks(14).LinkTabNam_2 = "NEEDS"
        SecondaryLinks(14).KeyofLinkTable_3 = "ASECTION_KEY"
        SecondaryLinks(15).TabNam_0 = "ASSESSMENT_SECTION_DONE"
        SecondaryLinks(15).KeyOfTable_1 = "ASECTION_KEY"
        SecondaryLinks(15).LinkTabNam_2 = "STRENGTHS"
        SecondaryLinks(15).KeyofLinkTable_3 = "ASECTION_KEY"
        SecondaryLinks(16).TabNam_0 = "GOALS"
        SecondaryLinks(16).KeyOfTable_1 = "GOAL_KEY"
        SecondaryLinks(16).LinkTabNam_2 = "OBJECTIV"
        SecondaryLinks(16).KeyofLinkTable_3 = "GOAL_KEY"
        SecondaryLinks(17).TabNam_0 = "CLIENTS"
        SecondaryLinks(17).KeyOfTable_1 = "CLIENT_KEY"
        SecondaryLinks(17).LinkTabNam_2 = "PROGNOTE"
        SecondaryLinks(17).KeyofLinkTable_3 = "CLIENT_KEY"
        SecondaryLinks(17).LinkType_4 = "PROGNOTE.OBJ_KEY>0"
        SecondaryLinks(18).TabNam_0 = "ASSESSMENT_SECTION_DONE"
        SecondaryLinks(18).KeyOfTable_1 = "ASECTION_KEY"
        SecondaryLinks(18).LinkTabNam_2 = "RECOMMENDATIONS"
        SecondaryLinks(18).KeyofLinkTable_3 = "ASECTION_KEY"
        SecondaryLinks(19).TabNam_0 = "GOALS"
        SecondaryLinks(19).KeyOfTable_1 = "GOAL_KEY"
        SecondaryLinks(19).LinkTabNam_2 = "OBJECTIV"
        SecondaryLinks(19).KeyofLinkTable_3 = "GOAL_KEY"
        SecondaryLinks(20).TabNam_0 = "BHVPLANS"
        SecondaryLinks(20).KeyOfTable_1 = "BHVPLN_KEY"
        SecondaryLinks(20).LinkTabNam_2 = "RECOMMENDATIONS"
        SecondaryLinks(20).KeyofLinkTable_3 = "BHVPLN_KEY"
        SecondaryLinks(21).TabNam_0 = "OBJECTIV"
        SecondaryLinks(21).KeyOfTable_1 = "OBJ_KEY"
        SecondaryLinks(21).LinkTabNam_2 = "SCHEDULE"
        SecondaryLinks(21).KeyofLinkTable_3 = "OBJ_KEY"
        SecondaryLinks(22).TabNam_0 = "ASSESSMENT_DONE"
        SecondaryLinks(22).KeyOfTable_1 = "ASMDONE_KEY"
        SecondaryLinks(22).LinkTabNam_2 = "SERVOBJ"
        SecondaryLinks(22).KeyofLinkTable_3 = "ASMDONE_KEY"
        SecondaryLinks(23).TabNam_0 = "PLANS"
        SecondaryLinks(23).KeyOfTable_1 = "PLAN_KEY"
        SecondaryLinks(23).LinkTabNam_2 = "SERVOBJ"
        SecondaryLinks(23).KeyofLinkTable_3 = "PLAN_KEY"
        SecondaryLinks(24).TabNam_0 = "ASSESSMENT_SECTION_DONE"
        SecondaryLinks(24).KeyOfTable_1 = "ASECTION_KEY"
        SecondaryLinks(24).LinkTabNam_2 = "STRENGTHS"
        SecondaryLinks(24).KeyofLinkTable_3 = "ASECTION_KEY"
        SecondaryLinks(25).TabNam_0 = "GOALS"
        SecondaryLinks(25).KeyOfTable_1 = "GOAL_KEY"
        SecondaryLinks(25).LinkTabNam_2 = "STRENGTHS"
        SecondaryLinks(25).KeyofLinkTable_3 = "GOAL_KEY"
        SecondaryLinks(26).TabNam_0 = "CONTACTS"
        SecondaryLinks(26).KeyOfTable_1 = "CONTAC_KEY"
        SecondaryLinks(26).LinkTabNam_2 = "TEAMMEMB"
        SecondaryLinks(26).KeyofLinkTable_3 = "CONTAC_KEY"

        'SecondaryLinkCount = 26
        'public links[200,6]
        '*column 5 - where clause
        '*column 6 - check for duplication
        '        Links = ""
        Links(0).TabNam_0 = "CLIENTS"
        Links(0).KeyOfTable_1 = "CLIENT_KEY"
        Links(0).LinkTabNam_2 = "BEHAVIOR"
        Links(0).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(1).TabNam_0 = "CLIENTS"
        Links(1).KeyOfTable_1 = "CLIENT_KEY"
        Links(1).LinkTabNam_2 = "CONTACTS"
        Links(1).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(2).TabNam_0 = "CLIENTS"
        Links(2).KeyOfTable_1 = "CLIENT_KEY"
        Links(2).LinkTabNam_2 = "ASSESSMENTS_DONE"
        Links(2).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(3).TabNam_0 = "CLIENTS"
        Links(3).KeyOfTable_1 = "CLIENT_KEY"
        Links(3).LinkTabNam_2 = "ASSISDEV"
        Links(3).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(4).TabNam_0 = "CLIENTS"
        Links(4).KeyOfTable_1 = "CLIENT_KEY"
        Links(4).LinkTabNam_2 = "AI"
        Links(4).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(5).TabNam_0 = "CLIENTS"
        Links(5).KeyOfTable_1 = "CLIENT_KEY"
        Links(5).LinkTabNam_2 = "BHVPLANS"
        Links(5).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(6).TabNam_0 = "CLIENTS"
        Links(6).KeyOfTable_1 = "CLIENT_KEY"
        Links(6).LinkTabNam_2 = "BPREVENT"
        Links(6).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(7).TabNam_0 = "XXXXXX"
        Links(7).KeyOfTable_1 = "CLIENT_KEY"
        Links(7).LinkTabNam_2 = "XXXXXX"
        Links(7).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(8).TabNam_0 = "CLIENTS"
        Links(8).KeyOfTable_1 = "CLIENT_KEY"
        Links(8).LinkTabNam_2 = "BREPLACEPLAN"
        Links(8).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(9).TabNam_0 = "CLIENTS"
        Links(9).KeyOfTable_1 = "CLIENT_KEY"
        Links(9).LinkTabNam_2 = "BRESPONSEPLAN"
        Links(9).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(10).TabNam_0 = "CLIENTS"
        Links(10).KeyOfTable_1 = "CLIENT_KEY"
        Links(10).LinkTabNam_2 = "BTARGETS"
        Links(10).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(10).LinkType_4 = "BTARGETS.BHVPLN_KEY=0"
        Links(11).TabNam_0 = "CLIENTS"
        Links(11).KeyOfTable_1 = "CLIENT_KEY"
        Links(11).LinkTabNam_2 = "PROGNOTE"
        Links(11).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(11).LinkType_4 = "PROGNOTE.OBJ_KEY=0"
        Links(12).TabNam_0 = "CLIENTS"
        Links(12).KeyOfTable_1 = "CLIENT_KEY"
        Links(12).LinkTabNam_2 = "SCHEDULE"
        Links(12).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(13).TabNam_0 = "CLIENTS"
        Links(13).KeyOfTable_1 = "CLIENT_KEY"
        Links(13).LinkTabNam_2 = "DSM4DIAG"
        Links(13).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(14).TabNam_0 = "CLIENTS"
        Links(14).KeyOfTable_1 = "CLIENT_KEY"
        Links(14).LinkTabNam_2 = "ENROLL"
        Links(14).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(15).TabNam_0 = "CLIENTS"
        Links(15).KeyOfTable_1 = "CLIENT_KEY"
        Links(15).LinkTabNam_2 = "EVENTLOG"
        Links(15).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(16).TabNam_0 = "CLIENTS"
        Links(16).KeyOfTable_1 = "CLIENT_KEY"
        Links(16).LinkTabNam_2 = "GOALS"
        Links(16).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(17).TabNam_0 = "CLIENTS"
        Links(17).KeyOfTable_1 = "CLIENT_KEY"
        Links(17).LinkTabNam_2 = "GRANTS"
        Links(17).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(18).TabNam_0 = "CLIENTS"
        Links(18).KeyOfTable_1 = "CLIENT_KEY"
        Links(18).LinkTabNam_2 = "HYPOTHES"
        Links(18).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(18).LinkType_4 = "HYPOTHES.BHVPLN_KEY=0"
        Links(19).TabNam_0 = "CLIENTS"
        Links(19).KeyOfTable_1 = "CLIENT_KEY"
        Links(19).LinkTabNam_2 = "MEDS"
        Links(19).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(20).TabNam_0 = "CLIENTS"
        Links(20).KeyOfTable_1 = "CLIENT_KEY"
        Links(20).LinkTabNam_2 = "MEDWATCH"
        Links(20).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(21).TabNam_0 = "CLIENTS"
        Links(21).KeyOfTable_1 = "CLIENT_KEY"
        Links(21).LinkTabNam_2 = "NEEDS"
        Links(21).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(22).TabNam_0 = "CLIENTS"
        Links(22).KeyOfTable_1 = "CLIENT_KEY"
        Links(22).LinkTabNam_2 = "OBJECTIV"
        Links(22).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(23).TabNam_0 = "CLIENTS"
        Links(23).KeyOfTable_1 = "CLIENT_KEY"
        Links(23).LinkTabNam_2 = "PLACEMENT"
        Links(23).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(24).TabNam_0 = "CLIENTS"
        Links(24).KeyOfTable_1 = "CLIENT_KEY"
        Links(24).LinkTabNam_2 = "PLANS"
        Links(24).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(25).TabNam_0 = "CLIENTS"
        Links(25).KeyOfTable_1 = "CLIENT_KEY"
        Links(25).LinkTabNam_2 = "SERVOBJ"
        Links(25).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(26).TabNam_0 = "CLIENTS"
        Links(26).KeyOfTable_1 = "CLIENT_KEY"
        Links(26).LinkTabNam_2 = "REVIEWS"
        Links(26).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(27).TabNam_0 = "CLIENTS"
        Links(27).KeyOfTable_1 = "CLIENT_KEY"
        Links(27).LinkTabNam_2 = "CAREPLAN"
        Links(27).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(28).TabNam_0 = "CLIENTS"
        Links(28).KeyOfTable_1 = "CLIENT_KEY"
        Links(28).LinkTabNam_2 = "RECOMMENDATIONS"
        Links(28).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(28).LinkType_4 = "GOAL_KEY=0 AND ASECTION_KEY=0"
        Links(29).TabNam_0 = "CLIENTS"
        Links(29).KeyOfTable_1 = "CLIENT_KEY"
        Links(29).LinkTabNam_2 = "STAYS"
        Links(29).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(30).TabNam_0 = "CLIENTS"
        Links(30).KeyOfTable_1 = "CLIENT_KEY"
        Links(30).LinkTabNam_2 = "STRENGTHS"
        Links(30).KeyofLinkTable_3 = "CLIENT_KEY"
        Links(31).TabNam_0 = "CLIENTS"
        Links(31).KeyOfTable_1 = "CLIENT_KEY"
        Links(31).LinkTabNam_2 = "TEAMMEMB"
        Links(31).KeyofLinkTable_3 = "CLIENT_KEY"
        If Not ImpExpConnectionOpen Then
            Try
                'oConnection.Open()
                oCmd = oConnection.CreateCommand
                ImpExpConnectionOpen = True
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        End If
        Dim daHaveTable As New OdbcDataAdapter
        Dim dsHaveTable As New DataSet
        Dim cmdHaveTable As OdbcCommand
        Dim tq As String = "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE lower(INFORMATION_SCHEMA.TABLES.TABLE_NAME)='billdata'"
        Try
            cmdHaveTable.CommandText = tq
            daHaveTable.SelectCommand = cmdHaveTable
            daHaveTable.Fill(dsHaveTable, "billdata")
            If dsHaveTable.Tables("billdata").Rows.Count < 0 Then
                Links(32).TabNam_0 = "XXXXXX"
                Links(32).KeyOfTable_1 = "CLIENT_KEY"
                Links(32).LinkTabNam_2 = "XXXXXX"
                Links(32).KeyofLinkTable_3 = "CLIENT_KEY"
            Else
                Links(32).TabNam_0 = "CLIENTS"
                Links(32).KeyOfTable_1 = "CLIENT_KEY"
                Links(32).LinkTabNam_2 = "BILLDATA"
                Links(32).KeyofLinkTable_3 = "CLIENT_KEY"
            End If
        Catch ex As Exception
            Links(32).TabNam_0 = "XXXXXX"
            Links(32).KeyOfTable_1 = "CLIENT_KEY"
            Links(32).LinkTabNam_2 = "XXXXXX"
            Links(32).KeyofLinkTable_3 = "CLIENT_KEY"
        End Try
        Links(33).TabNam_0 = "PLANS"
        Links(33).KeyOfTable_1 = "PLAN_KEY"
        Links(33).LinkTabNam_2 = "SIGNEDDOCS"
        Links(33).KeyofLinkTable_3 = "PLAN_KEY"
        Links(34).TabNam_0 = "ASSESSMENT_SECTION_DONE"
        Links(34).KeyOfTable_1 = "ASECTION_KEY"
        Links(34).LinkTabNam_2 = "RECOMMENDATIONS"
        Links(34).KeyofLinkTable_3 = "ASECTION_KEY"
        Links(34).LinkType_4 = "ASECTION_KEY>0"
        Links(35).TabNam_0 = "GOALS"
        Links(35).KeyOfTable_1 = "GOAL_KEY"
        Links(35).LinkTabNam_2 = "RECOMMENDATIONS"
        Links(35).KeyofLinkTable_3 = "GOAL_KEY"
        Links(35).LinkType_4 = "GOAL_KEY>0"
        Links(36).TabNam_0 = "OBJECTIV"
        Links(36).KeyOfTable_1 = "OBJ_KEY"
        Links(36).LinkTabNam_2 = "SESSIONS"
        Links(36).KeyofLinkTable_3 = "OBJ_KEY"
        Links(37).TabNam_0 = "OBJECTIV"
        Links(37).KeyOfTable_1 = "OBJ_KEY"
        Links(37).LinkTabNam_2 = "PROGNOTE"
        Links(37).KeyofLinkTable_3 = "OBJ_KEY"
        Links(37).LinkType_4 = "PROGNOTE.OBJ_KEY>0"
        Links(38).TabNam_0 = "SERVOBJ"
        Links(38).KeyOfTable_1 = "SERVOBJ_KEY"
        Links(38).LinkTabNam_2 = "TODOLISTTIMESLIP"
        Links(38).KeyofLinkTable_3 = "SERVOBJ_KEY"
        Links(39).TabNam_0 = "INVESTIGATIONS"
        Links(39).KeyOfTable_1 = "INVEST_KEY"
        Links(39).LinkTabNam_2 = "ACCOUNTS"
        Links(39).KeyofLinkTable_3 = "INVEST_KEY"
        Links(40).TabNam_0 = "ACCOUNTS"
        Links(40).KeyOfTable_1 = "STAFF_KEY"
        Links(40).LinkTabNam_2 = "STAFF"
        Links(40).KeyofLinkTable_3 = "STAFF_KEY"
        Links(41).TabNam_0 = "AI"
        Links(41).KeyOfTable_1 = "AI_KEY"
        Links(41).LinkTabNam_2 = "AI_INJUR"
        Links(41).KeyofLinkTable_3 = "AI_KEY"
        Links(42).TabNam_0 = "ASSESSMENT_DONE"
        Links(42).KeyOfTable_1 = "ASMDONE_KEY"
        Links(42).LinkTabNam_2 = "ASSESSMENT_SECTION_DONE"
        Links(42).KeyofLinkTable_3 = "ASMDONE_KEY"
        Links(43).TabNam_0 = "ASSESSMENT_SECTION_DONE"
        Links(43).KeyOfTable_1 = "ASECTION_KEY"
        Links(43).LinkTabNam_2 = "ASSESSMENT_ANSWERS"
        Links(43).KeyofLinkTable_3 = "ASECTION_KEY"
        Links(44).TabNam_0 = "ASSESSMENT_DONE"
        Links(44).KeyOfTable_1 = "ASSESSMENT_KEY"
        Links(44).LinkTabNam_2 = "ASSESSMENTS"
        Links(44).KeyofLinkTable_3 = "ASSESSMENT_KEY"
        Links(45).TabNam_0 = "ASSESSMENTS"
        Links(45).KeyOfTable_1 = "ASSESSMENT_KEY"
        Links(45).LinkTabNam_2 = "ASSESS_SECTION"
        Links(45).KeyofLinkTable_3 = "ASSESSMENT_KEY"
        Links(46).TabNam_0 = "ASSESS_SECTION"
        Links(46).KeyOfTable_1 = "SECTION_KEY"
        Links(46).LinkTabNam_2 = "ASSESSQUES"
        Links(46).KeyofLinkTable_3 = "SECTION_KEY"
        Links(47).TabNam_0 = "ASSESSMENTS"
        Links(47).KeyOfTable_1 = "ASSESSMENT_KEY"
        Links(47).LinkTabNam_2 = "ASPOSANSWR"
        Links(47).KeyofLinkTable_3 = "ASSESSMENT_KEY"
        Links(48).TabNam_0 = "ASSESS_SECTION"
        Links(48).KeyOfTable_1 = "SECTION_KEY"
        Links(48).LinkTabNam_2 = "ASPOSANSWR"
        Links(48).KeyofLinkTable_3 = "SECTION_KEY"
        Links(49).TabNam_0 = "ASSESSQUES"
        Links(49).KeyOfTable_1 = "QUEST_KEY"
        Links(49).LinkTabNam_2 = "ASPOSANSWR"
        Links(49).KeyofLinkTable_3 = "QUEST_KEY"
        Links(50).TabNam_0 = "ASSESSMENT_DONE"
        Links(50).KeyOfTable_1 = "STAFF_KEY"
        Links(50).LinkTabNam_2 = "STAFF"
        Links(50).KeyofLinkTable_3 = "STAFF_KEY"
        Links(51).TabNam_0 = "BEHAVIOR"
        Links(51).KeyOfTable_1 = "BEHAVIOR_KEY"
        Links(51).LinkTabNam_2 = "BEHFACTR"
        Links(51).KeyofLinkTable_3 = "BEHAVIOR_KEY"
        Links(52).TabNam_0 = "BEHAVIOR"
        Links(52).KeyOfTable_1 = "BEHAVIOR_KEY"
        Links(52).LinkTabNam_2 = "BEHINTER"
        Links(52).KeyofLinkTable_3 = "BEHAVIOR_KEY"
        Links(53).TabNam_0 = "BEHINTER"
        Links(53).KeyOfTable_1 = "STAFF_KEY"
        Links(53).LinkTabNam_2 = "STAFF"
        Links(53).KeyofLinkTable_3 = "STAFF_KEY"
        Links(54).TabNam_0 = "BHVPLANS"
        Links(54).KeyOfTable_1 = "STAFF_KEY"
        Links(54).LinkTabNam_2 = "STAFF"
        Links(54).KeyofLinkTable_3 = "STAFF_KEY"
        Links(55).TabNam_0 = "BHVPLANS"
        Links(55).KeyOfTable_1 = "BHVPLN_KEY"
        Links(55).LinkTabNam_2 = "BTARGETS"
        Links(55).KeyofLinkTable_3 = "BHVPLN_KEY"
        Links(56).TabNam_0 = "BTARGETS"
        Links(56).KeyOfTable_1 = "BTARGET_KEY"
        Links(56).LinkTabNam_2 = "BPREVENT"
        Links(56).KeyofLinkTable_3 = "BTARGET_KEY"
        Links(57).TabNam_0 = "BPREVENT"
        Links(57).KeyOfTable_1 = "STAFF_KEY"
        Links(57).LinkTabNam_2 = "STAFF"
        Links(57).KeyofLinkTable_3 = "STAFF_KEY"
        Links(58).TabNam_0 = "BTARGETS"
        Links(58).KeyOfTable_1 = "BTARGET_KEY"
        Links(58).LinkTabNam_2 = "BPREVENTPLAN"
        Links(58).KeyofLinkTable_3 = "BTARGET_KEY"
        Links(59).TabNam_0 = "BPREVENTPLAN"
        Links(59).KeyOfTable_1 = "STAFF_KEY"
        Links(59).LinkTabNam_2 = "STAFF"
        Links(59).KeyofLinkTable_3 = "STAFF_KEY"
        Links(60).TabNam_0 = "BTARGETS"
        Links(60).KeyOfTable_1 = "BTARGET_KEY"
        Links(60).LinkTabNam_2 = "BREPLACEPLAN"
        Links(60).KeyofLinkTable_3 = "BTARGET_KEY"
        Links(61).TabNam_0 = "BTARGETS"
        Links(61).KeyOfTable_1 = "BTARGET_KEY"
        Links(61).LinkTabNam_2 = "BRESPONSEPLAN"
        Links(61).KeyofLinkTable_3 = "BTARGET_KEY"
        Links(62).TabNam_0 = "BHVPLANS"
        Links(62).KeyOfTable_1 = "BHVPLN_KEY"
        Links(62).LinkTabNam_2 = "HYPOTHES"
        Links(62).KeyofLinkTable_3 = "BHVPLN_KEY"
        Links(63).TabNam_0 = "BTARGETS"
        Links(63).KeyOfTable_1 = "BTARGET_KEY"
        Links(63).LinkTabNam_2 = "BWATCH"
        Links(63).KeyofLinkTable_3 = "BTARGET_KEY"
        Links(64).TabNam_0 = "CAREPLAN"
        Links(64).KeyOfTable_1 = "STAFF_KEY"
        Links(64).LinkTabNam_2 = "STAFF"
        Links(64).KeyofLinkTable_3 = "STAFF_KEY"
        Links(65).TabNam_0 = "CAREPLAN"
        Links(65).KeyOfTable_1 = "CAREPLAN_KEY"
        Links(65).LinkTabNam_2 = "CAREPLANCONDITIONS"
        Links(65).KeyofLinkTable_3 = "CAREPLAN_KEY"
        Links(66).TabNam_0 = "CAREPLAN"
        Links(66).KeyOfTable_1 = "CAREPLAN_KEY"
        Links(66).LinkTabNam_2 = "CAREPLANDISEASES"
        Links(66).KeyofLinkTable_3 = "CAREPLAN_KEY"
        Links(67).TabNam_0 = "CAREPLAN"
        Links(67).KeyOfTable_1 = "CAREPLAN_KEY"
        Links(67).LinkTabNam_2 = "CAREPLANINTERVENTIONS"
        Links(67).KeyofLinkTable_3 = "CAREPLAN_KEY"
        Links(68).TabNam_0 = "CAREPLAN"
        Links(68).KeyOfTable_1 = "CAREPLAN_KEY"
        Links(68).LinkTabNam_2 = "CAREPLANPLANNINGITEMS"
        Links(68).KeyofLinkTable_3 = "CAREPLAN_KEY"
        Links(69).TabNam_0 = "CAREPLANDISEASES"
        Links(69).KeyOfTable_1 = "ICD9_KEY"
        Links(69).LinkTabNam_2 = "ICD9"
        Links(69).KeyofLinkTable_3 = "ICD9_KEY"
        Links(70).TabNam_0 = "CAREPLANINTERVENTIONS"
        Links(70).KeyOfTable_1 = "SO_RESP_KEY"
        Links(70).LinkTabNam_2 = "STAFF"
        Links(70).KeyofLinkTable_3 = "STAFF_KEY"
        Links(71).TabNam_0 = "CLIENTS"
        Links(71).KeyOfTable_1 = "RESP_KEY"
        Links(71).LinkTabNam_2 = "STAFF"
        Links(71).KeyofLinkTable_3 = "STAFF_KEY"
        Links(72).TabNam_0 = "CLIENTS"
        Links(72).KeyOfTable_1 = "BHVRSP_KEY"
        Links(72).LinkTabNam_2 = "STAFF"
        Links(72).KeyofLinkTable_3 = "STAFF_KEY"
        Links(73).TabNam_0 = "DSM4DIAG"
        Links(73).KeyOfTable_1 = "RESP_KEY"
        Links(73).LinkTabNam_2 = "STAFF"
        Links(73).KeyofLinkTable_3 = "STAFF_KEY"
        Links(74).TabNam_0 = "ENROLL"
        Links(74).KeyOfTable_1 = "PROV_KEY"
        Links(74).LinkTabNam_2 = "PROVIDER"
        Links(74).KeyofLinkTable_3 = "PROV_KEY"
        Links(75).TabNam_0 = "ENROLL"
        Links(75).KeyOfTable_1 = "RESP_KEY"
        Links(75).LinkTabNam_2 = "STAFF"
        Links(75).KeyofLinkTable_3 = "STAFF_KEY"
        Links(76).TabNam_0 = "EVENTLOG"
        Links(76).KeyOfTable_1 = "AUTH_KEY"
        Links(76).LinkTabNam_2 = "STAFF"
        Links(76).KeyofLinkTable_3 = "STAFF_KEY"
        Links(77).TabNam_0 = "GOALS"
        Links(77).KeyOfTable_1 = "GOAL_KEY"
        Links(77).LinkTabNam_2 = "GOALNOTES"
        Links(77).KeyofLinkTable_3 = "GOAL_KEY"
        Links(78).TabNam_0 = "GOALS"
        Links(78).KeyOfTable_1 = "RESP_KEY"
        Links(78).LinkTabNam_2 = "STAFF"
        Links(78).KeyofLinkTable_3 = "STAFF_KEY"
        Links(79).TabNam_0 = "XXXXXX"
        Links(79).KeyOfTable_1 = "GOAL_KEY"
        Links(79).LinkTabNam_2 = "XXXXXX"
        Links(79).KeyofLinkTable_3 = "GOAL_KEY"
        Links(80).TabNam_0 = "BEHAVIOR"
        Links(80).KeyOfTable_1 = "BEHAVIOR_KEY"
        Links(80).LinkTabNam_2 = "INCIDENT_ASPECTS"
        Links(80).KeyofLinkTable_3 = "BEHAVIOR_KEY"
        Links(81).TabNam_0 = "AI"
        Links(81).KeyOfTable_1 = "AI_KEY"
        Links(81).LinkTabNam_2 = "INVESTIGATIONS"
        Links(81).KeyofLinkTable_3 = "AI_KEY"
        Links(82).TabNam_0 = "INVESTIGATIONS"
        Links(82).KeyOfTable_1 = "CONDUCT_KEY"
        Links(82).LinkTabNam_2 = "STAFF"
        Links(82).KeyofLinkTable_3 = "STAFF_KEY"
        Links(83).TabNam_0 = "INVESTIGATIONS"
        Links(83).KeyOfTable_1 = "INVEST_KEY"
        Links(83).LinkTabNam_2 = "NOTIFICATIONS"
        Links(83).KeyofLinkTable_3 = "INVEST_KEY"
        Links(84).TabNam_0 = "NEEDS"
        Links(84).KeyOfTable_1 = "STAFF_KEY"
        Links(84).LinkTabNam_2 = "STAFF"
        Links(84).KeyofLinkTable_3 = "STAFF_KEY"
        Links(85).TabNam_0 = "NOTIFICATIONS"
        Links(85).KeyOfTable_1 = "STAFF_KEY"
        Links(85).LinkTabNam_2 = "STAFF"
        Links(85).KeyofLinkTable_3 = "STAFF_KEY"
        Links(86).TabNam_0 = "OBJECTIV"
        Links(86).KeyOfTable_1 = "RESP_KEY"
        Links(86).LinkTabNam_2 = "STAFF"
        Links(86).KeyofLinkTable_3 = "STAFF_KEY"
        Links(87).TabNam_0 = "INVESTIGATIONS"
        Links(87).KeyOfTable_1 = "INVEST_KEY"
        Links(87).LinkTabNam_2 = "OVERSIGHTS"
        Links(87).KeyofLinkTable_3 = "INVEST_KEY"
        Links(88).TabNam_0 = "OVERSIGHTS"
        Links(88).KeyOfTable_1 = "STAFF_KEY"
        Links(88).LinkTabNam_2 = "STAFF"
        Links(88).KeyofLinkTable_3 = "STAFF_KEY"
        Links(89).TabNam_0 = "PROGNOTE"
        Links(89).KeyOfTable_1 = "WRITER_KEY"
        Links(89).LinkTabNam_2 = "STAFF"
        Links(89).KeyofLinkTable_3 = "STAFF_KEY"
        Links(90).TabNam_0 = "RECOMMENDATIONS"
        Links(90).KeyOfTable_1 = "STAFF_KEY"
        Links(90).LinkTabNam_2 = "STAFF"
        Links(90).KeyofLinkTable_3 = "STAFF_KEY"
        Links(91).TabNam_0 = "REVIEWS"
        Links(91).KeyOfTable_1 = "STAFF_KEY"
        Links(91).LinkTabNam_2 = "STAFF"
        Links(91).KeyofLinkTable_3 = "STAFF_KEY"
        Links(92).TabNam_0 = "SCHEDULE"
        Links(92).KeyOfTable_1 = "RESP_KEY"
        Links(92).LinkTabNam_2 = "STAFF"
        Links(92).KeyofLinkTable_3 = "STAFF_KEY"
        Links(93).TabNam_0 = "SERVOBJ"
        Links(93).KeyOfTable_1 = "ASSESSMENT_KEY"
        Links(93).LinkTabNam_2 = "ASSESSMENTS"
        Links(93).KeyofLinkTable_3 = "ASSESSMENT_KEY"
        Links(94).TabNam_0 = "SERVOBJ"
        Links(94).KeyOfTable_1 = "RESP_KEY"
        Links(94).LinkTabNam_2 = "STAFF"
        Links(94).KeyofLinkTable_3 = "STAFF_KEY"
        Links(95).TabNam_0 = "SESSIONS"
        Links(95).KeyOfTable_1 = "RESP_KEY"
        Links(95).LinkTabNam_2 = "STAFF"
        Links(95).KeyofLinkTable_3 = "STAFF_KEY"
        Links(96).TabNam_0 = "SIGNEDDOCS"
        Links(96).KeyOfTable_1 = "STAFF_KEY"
        Links(96).LinkTabNam_2 = "STAFF"
        Links(96).KeyofLinkTable_3 = "STAFF_KEY"
        Links(97).TabNam_0 = "STRENGTHS"
        Links(97).KeyOfTable_1 = "STAFF_KEY"
        Links(97).LinkTabNam_2 = "STAFF"
        Links(97).KeyofLinkTable_3 = "STAFF_KEY"
        Links(98).TabNam_0 = "TEAMMEMB"
        Links(98).KeyOfTable_1 = "STAFF_KEY"
        Links(98).LinkTabNam_2 = "STAFF"
        Links(98).KeyofLinkTable_3 = "STAFF_KEY"
        tq = "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE lower(INFORMATION_SCHEMA.TABLES.TABLE_NAME)='seizures'"
        Try
            cmdHaveTable.CommandText = tq
            daHaveTable.SelectCommand = cmdHaveTable
            daHaveTable.Fill(dsHaveTable, "seizures")
            If dsHaveTable.Tables("seizures").Rows.Count < 0 Then
                Links(99).TabNam_0 = "XXXXXX"
                Links(99).KeyOfTable_1 = "CLIENT_KEY"
                Links(99).LinkTabNam_2 = "XXXXXX"
                Links(99).KeyofLinkTable_3 = "CLIENT_KEY"
            Else
                Links(99).TabNam_0 = "CLIENTS"
                Links(99).KeyOfTable_1 = "CLIENT_KEY"
                Links(99).LinkTabNam_2 = "SEIZURES"
                Links(99).KeyofLinkTable_3 = "CLIENT_KEY"
            End If
        Catch ex As Exception
            Links(99).TabNam_0 = "XXXXXX"
            Links(99).KeyOfTable_1 = "CLIENT_KEY"
            Links(99).LinkTabNam_2 = "XXXXXX"
            Links(99).KeyofLinkTable_3 = "CLIENT_KEY"
        End Try
        Links(100).TabNam_0 = "PPSREPO"
        Links(100).KeyOfTable_1 = "PPSREP_KEY"
        Links(100).LinkTabNam_2 = "SUBREPO"
        Links(100).KeyofLinkTable_3 = "PPSREPO_KEY"
        oConnection.Close()
        ImpExpConnectionOpen = False
    End Sub


End Class
