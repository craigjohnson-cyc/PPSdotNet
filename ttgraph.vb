Module ttgraph
    Public c_begin, c_end
    Public amp, days, patt, sym, colr
base="PXP"
toledya=.f.
elog=""
Do getconn
oPrintnote = createobject("ADODB.Recordset")
oPrintnote.ActiveConnection = oConnection
oq="select clients.fname, clients.mname, clients.lname, clients.clientno, clients.client_key, objectiv.objno, objectiv.obj_key, objectiv.progtitle, objectiv.taskanal, objectiv.taskanalcount, objectiv.perflevel, objectiv.perflevelcount "
oq=oq+"from objectiv left outer join clients on objectiv.client_key = clients.client_key, sysinfo"
oq = upper(oq)
oqw = " where objectiv.totaltask=1 and objectiv.priority=1"
oord=" order by clients.lname,clients.fname,clients.mname,clients.client_key"
oord = upper(oord)
If "" = oqw
  oqw = upper(whereclause)
Else
    If "" = whereclause
    Else
    oqw = oqw + stuff(whereclause,at(" WHERE ",whereclause),6," AND ")
  End If
    End If
oquery = oq + oqw + oord
oPrintnote.Open(oquery, , 1, 3)
For Each Error In oConnection.Errors
    If error.number<>0
    elog=elog+error.description+' #'+ltrim(str(error.number,14))+chr(13)+chr(10)
  End If
    Next Error
If "" <> elog
  wcs=strtofile(oquery,"report_o.err")
  timedmessage(elog)
Else
    Set print Font "Arial",12
  Declare sbrowse[50]()
    If devout = "PRINT"
    If "" = devprinname
    Set printer To Default
    Else
    Set printer To name "&devprinname"
    End If
    End If
    Set devi To &devout
  Do While .not.oPrintnote.eof
    Do onettgraf
    If devout = "PRINT"
    Set print To
      Set print font "Arial",12
    Else
      @  1,0 say ""
    End If
    oPrintnote.MoveNext
  enddo
  Set devi To scre
End If
release c_begin, c_end
oPrintnote.close
oPrintnote=""
release oPrintnote
    Do dropconn

procedure onettgraf
local backp
backp=recno()
vtD= "Total Task Graph for "+refertotrain+" #"+ltrim(trim(oPrintnote.fields("objno").value))+": "+trim(oPrintnote.fields("progtitle").value)
@ prow()+2.9,2 say vtD Font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
@ prow()+1,2 say trim(oPrintnote.fields("fname").value)+trim(" "+trim(oPrintnote.fields("mname").value))+" "+trim(oPrintnote.fields("lname").value)+",   "+"#"+oPrintnote.fields("clientno").value Font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
@ prow()+1,2   SAY replicate("_",100) Font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
nmses=1
propname=base+ltrim(str(foolya,5))+".BMP"
Do ttgraphmaker with propname
foolya=foolya+1
fhp=fontmetric(1,"Arial",12)*3
fwp=fontmetric(6,"Arial",12)*3
tis=1280/fhp
tat=3146/fwp
holderro=on("error")
On Error gaff=.f.
@ prow()+1.3,2 say propname BITMAP isometric SIZE tis,tat
On Error &holderro
@ prow()+22.8,2 SAY replicate("_",100) Font "Arial",12 style "T" color rgb(0,0,0,255,255,255)
Erase & propname

    Function ttgraphmaker()
        parameters(fn)
        workobjkey = oPrintnote.fields("obj_key").value
        workclikey = oPrintnote.fields("client_key").value
        gform = createobject("GForm")
        gform.closable = .f.
                If right(fn, 13) = "\revimage.bmp" Then
            gform.height = 168
        gform.width = 504
        Else
        gform.height = 523
        gform.width = 887
        End If
        gform.addobject("graf", "PPSGraph")
        gform.addproperty("taskanal[" + ltrim(str(max(1, oPrintnote.fields("taskanalcount").value), 4)) + "]")
        gform.addproperty("taskanalcount")
        gform.addproperty("perflevels[" + ltrim(str(max(1, oPrintnote.fields("taskanalcount").value), 4)) + "]")
        gform.addproperty("perflevelscount")
        gform.perflevelscount = oPrintnote.fields("perflevelcount").value
Declare gform.perflevels[max(1, gform.perflevelscount)]
        _MLINE = 0
        For z = 1 To gform.perflevelscount
            gform.perflevels([z] = mline(oPrintnote.fields("perflevel").value, 1, _MLINE))
        Next
        gform.taskanalcount = oPrintnote.fields("taskanalcount").value
Declare gform.taskanal[max(1, gform.taskanalcount)]
gform.taskanal[1]=""
        _MLINE = 0
        For z = 1 To gform.taskanalcount
            gform.taskanal([z] = mline(oPrintnote.fields("taskanal").value, 1, _MLINE))
        Next
        gform.addproperty("openobjkey")
        gform.openobjkey = workobjkey
        If right(fn, 13) = "\revimage.bmp" Then
            gform.graf.height = 168
            gform.graf.width = 504
            If gform.taskanalcount > 16 Then
                gform.graf.FontSize = 8
                gform.graf.HoldFontSize = 8
            Else
                gform.graf.FontSize = 9
                gform.graf.HoldFontSize = 9
            End If
    Else
            gform.graf.height = 523
            gform.graf.width = 887
            If gform.taskanalcount > 16 Then
                gform.graf.FontSize = 8
                gform.graf.HoldFontSize = 8
            Else
                gform.graf.FontSize = 10
                gform.graf.HoldFontSize = 10
            End If
    End If
        gform.graf.activetop = 0.07
        gform.graf.activeleft = 0.07
        gform.graf.activebot = 0.9
        gform.graf.activeright = 0.81
        gform.graf.tobeprinted = 1
gform.visible=.t.
gform.formok.visible=.f.
gform.formapply.visible=.f.
gform.formcancel.visible=.f.
        gform.graf.loadtotaltask()
        gform.graf.File2Write2 = fn
        gform.graf.init()
gform.graf.visible=.t.
        gform.graf.refresh()
        gform.graf.MakeBMP = 1
        gform.graf.destroy()
        gform.destroy()
        st = time()
        Do While st = time()
            enddo()
            st = time()
            Do While st = time()
                enddo()

End Module
