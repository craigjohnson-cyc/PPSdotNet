* Displaying an HTML help file in Visual Foxpro using the
* HTML Help APIs.

#DEFINE HH_HELP_CONTEXT 15
 
* change this line to reflect the location of your Chm file
lcSampleHelp = "C:\test\TEST.CHM"
* change this line to reflect the location of your Ocx file
lcHhctrl="c:\temp\hhctrl.ocx"
* change this line to reflect the ContextID in your helpfile
liSampleContext = 122

* This function is dependent on the version of hhctrl.ocx that was
* installed on the machine creating the html helpfile
DECLARE INTEGER HtmlHelp IN (lcHhctrl) INTEGER hwndCaller, ;
	STRING pszFile, INTEGER uCommand, INTEGER dwData

* determine the hwnd of the calling application
* mainhwnd() will tell us the handle of the VFP desktop
SET LIBRARY TO SYS(2004) + "foxtools.fll"
m.hwndCaller = mainhwnd()
SET LIBRARY TO

* return value is the window handle of the html help window
hwndHelp = HtmlHelp(m.hwndCaller, lcSampleHelp, HH_HELP_CONTEXT, liSampleContext)

