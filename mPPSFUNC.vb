Imports System
Imports System.data.SqlClient
Imports System.Data.Odbc
Imports System.Drawing.Font
Imports System.Windows.Forms
Imports System.IO
Imports System.IO.IsolatedStorage
Imports System.Security
Imports System.Security.Cryptography
Imports System.Runtime.InteropServices
Imports System.Xml
Imports Microsoft.Win32
Imports System.Text
Imports System.Collections



Public Module mPPSFUNC

    Public lDebug As Boolean = True

    Public ContainerOpen As Boolean = False
    Public EmptyGsel As Boolean = False
    Public FillingEmptyGsel As Boolean = False
    Public patchlog As String = ""
    Public ReferToCP As String = ""
    Public ReferToCli As String = ""
    Public ReferToCliS As String = ""
    Public ReferToProv As String = ""
    Public ReferToPlan As String = ""
    Public xCaseMan As String = ""
    Public ReferToTrain As String = ""
    Public ReferToServ As String = ""
    Public ReferToGoal As String = ""
    Public ReferToObj As String = ""
    Public ReferToStep As String = ""
    Public ReferToQMRP As String = ""
    Public Structure struCtrls
        Public ctrl_name As String
        Public ctrl_handle As Integer
        Public ctrl_resized As Boolean
    End Structure
    Public Structure struCarePlan
        Public careplanname As String
        Public StartDate As Date
        Public enddate As Date
        Public is_current As Boolean
        Public memo As String
        Public diagnosis As String
        Public subjectivedata As String
        Public objectivedata As String
        Public etiology As String
        Public evaluation As String
        Public completeddate As Date
        Public dsm4_key As Integer
        Public staff_key As Integer
        Public client_key As Integer
        Public careplanlib_key As Integer
        Public careplan_key As Integer
    End Structure
    Public Structure struStaff
        Public StaffName As String
        Public StaffKey As Integer
    End Structure
    Public Structure struAllObj
        Public ObjNo_Title As String
        Public ObjKey As Integer
        Public ObjNo As String
        Public ProgTitle As String
    End Structure
    Public Structure struProductCodes
        Public ProcDescription As String
        Public ProcCode As String
        Public ProcProductCode As String
        Public ProcModifer As String
        Public ProcCharge As Single
        Public ProcID As Integer
    End Structure
    Public Structure struTableNames
        Public TableName As String
        Public TableKeyName As String
    End Structure
    Public Structure struTableInfo
        Public TableName As String
        Public TableKeyName As String
        Public CanSelect As Boolean
        Public CanInsert As Boolean
        Public CanUpdate As Boolean
        Public CanDelete As Boolean
    End Structure
    Public Structure struFileInfo
        Public FileName As String
        Public FileSize As Integer
        Public FileDate As Date
        Public FileTime As String
        Public FileAttributes As String
    End Structure
    Public Structure struClients
        Public clifull As String
        Public clikey As Integer
    End Structure
    Public Structure struProviders
        Public ProvName As String
        Public ProvKey As Integer
        Public ProvNo As String
    End Structure

    'Custom code flags
    Public CustomCode As String
    Public IsReadOnly As Boolean = False
    Public glCustom_GIMN As Boolean = False
    Public glCustomWRC As Boolean = False
    Public glCustomGIMN As Boolean = False
    Public glCustomBos As Boolean = False
    Public glCustomCalif As Boolean = False
    Public glcustomBrass As Boolean = False
    Public glCustomDPI As Boolean = False
    Public glCustomFLARCNC As Boolean = False
    Public glCustomSPARC As Boolean = False
    '
    Public mAssessment_key As Integer = -9
    Public mAsmdone_key As Integer = -9
    Public mServObj_key As Integer = -9
    Public mStafEval_key As Integer = -9
    Public mUnit_key As Integer = -9
    Public DoDefault As Boolean = False
    Public CancelGselEdit As Boolean = False
    Public InEdit As Boolean = False
    Public ProductCodes(0) As struProductCodes
    Public san As String = ""
    Public RptName As String = ""
    Public ppsActiveForm As String = ""
    Public NotMixed As Boolean = False
    Public NewCP(0) As struCarePlan
    Public CompatMode As Boolean = False
    Public strconn As String = ""
    Public odbcdatabase As String = ""
    Public odbcservername As String = ""
    Public odbcusername As String = ""
    Public loginpass As String = ""
    Public openclikey As Integer = 0
    Public openclifname As String = ""
    Public AgencyName As String = ""
    Public KeepOpen As Boolean = False
    Public bailpps As Boolean = False
    Public fatchance As Boolean = False
    Public ident As Boolean = False
    Public usecriteria As Boolean = False
    Public GoDirectlyToJail As Boolean = False
    Public InsertNow As Boolean = False
    Public nodupobjno As Boolean = False
    Public usecensus As Boolean = False
    Public norequser As Boolean = False
    Public usersorevhist As Boolean = False
    Public preopencli As Boolean = False
    Public strEZClaimServer As String = ""
    Public strEZClaimDataBase As String = ""
    Public reviewtyps(0) As String
    Public reviewtypcount As Integer = 0
    Public reviewprefixes(0) As String
    Public revprefixcount As Integer = 0
    'Billing flags
    Public gbHaveEZClaimServer As Boolean = False
    Public gbImplementBilling As Boolean = False
    Public gbHaveBillData As Boolean = False
    Public gbHaveEZClaimDefaults As Boolean = False
    Public gbHaveDBDoc As Boolean = False
    Public gbHaveCensus As Boolean = False
    Public gbCensusInit As Boolean = False
    Public gbBillICFMR As Boolean = False
    Public gbBillWaiver As Boolean = False
    Public m_procodefil As String
    Public timeoutintervalinseconds As Integer
    Public tdate, effdate, meet, furtherdesc As String
    Public gothelp As String = ""
    Public gotwp As String = ""
    Public gotmsword As String = ""
    Public wp2use As String = ""
    Public wordexe As String = ""
    Public isoffice97 As String = ""
    Public wordperfectexe As String = ""
    Public mswordexe As String = ""
    Public thisagency As String = ""
    Public thissubagency As String = ""
    Public WordPath As String = ""
    Public userlast As String = ""
    Public userfirst As String = ""
    Public usermiddle As String = ""
    Public userloc As String = ""
    Public ppsrepno As String = ""
    Public ppsrepname As String = ""
    Public userlevel As Integer = -9
    Public userstafky As Integer = -9
    Public minpasslen As Integer = -9
    Public usergroup As Decimal = False
    Public userallrig As Boolean = False
    Public UserIsSysAdmin As Boolean = False
    Public mviewpage1 As Boolean = False
    Public mviewpage2 As Boolean = False
    Public mviewpage3 As Boolean = False
    Public mviewpage4 As Boolean = False
    Public mviewpage5 As Boolean = False
    Public mviewpage7 As Boolean = False
    Public mviewpage8 As Boolean = False
    Public mviewvision As Boolean = False
    Public advansecur As Boolean = False
    Public mblocksign As Boolean = False
    Public prefer_wp As Boolean = False
    Public nocli As Boolean = False
    Public aname As String = ""
    Public altcli As String = ""
    Public plannm As String = ""
    Public openlast As String = ""
    Public openfirst As String = ""
    Public openmiddle As String = ""
    Public openclino As String = ""
    Public opengender As String = ""
    Public CliScresPage As String = ""
    Public VisiPage As String = ""
    Public CliVisiPage As String = ""
    Public TrainObjPage As String = ""
    Public CarePlanPage As String = ""
    Public ShowPPTPage As String = ""
    Public OpenObjNam As String = ""
    Public OpenObjNo As String = ""
    Public OpenObjKey As Integer = -9

    Public visioname1 As String = ""
    Public visioname2 As String = ""
    Public visioname3 As String = ""
    Public visioname4 As String = ""
    Public visioname5 As String = ""
    Public visioname6 As String = ""
    Public visioname7 As String = ""
    Public visioname8 As String = ""
    Public admit As Date = #1/1/1900#
    Public oCmd As New OdbcCommand
    Public TemplateScreenPage As Integer = 0
    Public defasize As Integer = 10
    Public defafont As String = "Arial"
    Public picklistsize As Integer = 10
    Public picklistmedm As Integer = 9
    Public picklistsmall As Integer = 8
    Public pickliststyle As String = "N"
    Public picklistdn As Integer = 0
    Public picklistmd As Integer = 0
    Public picklistsd As Integer = 0
    Public clilimit As Integer = 0
    Public progpath As String = Application.StartupPath
    'localuserappprogpath
    Public AssessmentKey As Integer = 0
    Public AsmDoneKey As Integer = 0
    Public ServObjKey As Integer = 0
    Public FromToDo As Boolean = True
    Public FromPlans As Boolean = False
    Public FromEventLog As Boolean = False
    Public foolya As Integer = 1
    Public FromCarePlan As Boolean = False
    Public FromRec As Boolean = False
    Public FromGoals As Boolean = False
    Public FromAssess As Boolean = False
    Public FromAddAewObjective As Boolean = False
    Public PPSFontRay
    Public widthDiff, heightDiff, borderSize, heightTitleBar
    Public PPSMainForm, CliWindForm, ToDoForm, FindCliForm, LogInForm, StafForm, ContactsForm, CliForm, ReportForm, VisionForm, ProviderForm, StaffForm, GoalsForm, TrainObjForm, ServObjForm, mpfform
    Public CliScresForm, EventLogForm, AIForm, RecommendForm, ShowPPTForm, ChangePWForm, PPSUserInfoForm, AboutPPSForm, RevealIPForm, PPSHelpForm, FedRegsForm, DataBrowForm, ModiRepoForm, PurgeryForm
    Public SQLCommandForm, ToExcelForm, TransporterForm, DupLearnForm, AI_GraphForm, AdminTaskForm, FnotesForm, CaptureAuditTrailForm, CensusForm, ExportBillingP1Form, ExportBillingP2Form, BillDefaultform
    Public BillGroupsForm, AttendForm, PickListerForm, GlobalSkedForm, TemplateScreenForm, AgencySetForm, AdminUnitForm, UnitEvalForm, StaffEvalForm, SecurForm, ExportBillClientsForm, StartEZClaimServerForm
    Public AssessLibForm, MasterPlanFolderForm, ProgLibForm, BehavLibForm, NursingCarePlanLibForm, NCPComponentLibForm, AssessorForm, PassWordForm, AssessLibOptsForm
    Public DataEntForm, BehaviorForm, ReviewForm, RecommendationsForm, RevPickerForm, NursingCarePlanForm, BhvPlanForm, ImpExpCliForm
    Public TableInfo(0) As struTableInfo
    Public tabledex As Integer
    Public allClient() As struClients
    Public allStaff(0) As struStaff
    Public AllObj(0) As struAllObj
    Public TableNames(0) As struTableNames
    Public AllProviders() As struProviders
    Public alldomain(0)
    Public Structure struAssess
        Public Assessment As String
        Public AssessKey As Integer
    End Structure
    Public allAssess() As struAssess
    Public TrainObjTitleRay(0) As String
    Public TrainObjKeyRay(0) As Integer
    Public CarePlanTitleRay(0) As String
    Public CarePlanKeyRay(0) As Integer
    Public BPlanKeyRay(0) As Integer
    Public BPlanTitleRay(0) As String
    Public Structure struBhvPlanTitles
        Public BhvPlanTitle As String
        Public BhvPlanKey As Integer
    End Structure
    Public BhvPlanTitleRay() As struBhvPlanTitles
    Public Structure struOpenObj
        Public OpenObjKey As Integer
        Public OpenObjNo As String
        Public OpenObjName As String
    End Structure
    Public OpenObj() As struOpenObj
    Public FromTrainObj As Boolean = False
    ' Program Lib fields
    Public Structure SeleProgLib
        Public ProgLibObjNo As String
        Public ProgLibProgTitle As String
        Public ProgLibCondition As String
        Public ProgLibObjective As String
        Public ProgLibCriteriMon As Integer
        Public ProgLibCriteriLas As Integer
        Public ProgLibCriteriPer As String
        Public ProgLibStrategy As String
        Public ProgLibProgMeasur As Integer
        Public ProgLibData As String
        Public ProgLibIncrease As Boolean
        Public ProgLibTaskAnal As String
        Public ProgLibTaskAnalCount As Integer
        Public ProgLibChainType As Integer
        Public ProgLibIndepYesNo As Boolean
        Public ProgLibPerfLevel As String
        Public ProgLibPerfLevelCount As Integer
        Public ProgLibEvalMon As Integer
        Public ProgLibEvalDay As Integer
        Public ProgLibStartDate As Date
        Public ProgLibTarget As Date
        Public ProgLibCompleted As Date
        Public ProgLibPriority As Boolean
        Public ProgLibIs_Service As Boolean
        Public ProgLibUseBaseLin As Boolean
        Public ProgLibBaseStep As Integer
        Public ProgLibUseSubTarg As Boolean
        Public ProgLibSubTarStep As Integer
        Public ProgLibResp_key As Integer
        Public ProgLibDiscipline As String
        Public ProgLibProgSteps As String
        Public ProgLibProgStepsCount As Integer
        Public ProgLibTotalTask As Boolean
        Public ProgLibEnv_factor As Boolean
        Public ProgLibAmplified As String
        Public ProgLibGoalNo As String
        Public ProgLibResFull As String
        Public ProgLibIs_current As Boolean
        Public ProgLibLongGoal As String
        Public ProgLibTitle As String
        Public ProgLibStatus As String
        Public ProgLibCriteria As String
        Public ProgLibTermDate As Date
        Public ProgLibStrategy2 As String
        Public ProgLibStrategy3 As String
        Public ProgLibStrategy4 As String
        Public ProgLibStrategy5 As String
        Public ProgLibStrategy6 As String
        Public ProgLibEvalMethod As String
        Public ProgLibHasProgram As Boolean
        Public ProgLibRevFirst As String
        Public ProgLibRevLast As String
        Public ProgLibObj_key As Integer
    End Structure
    Public SelectedProg As SeleProgLib
    '
    Public DataReload As Boolean = False
    Public listoldcli As Boolean = False
    Public listoldstaff As Boolean = False
    Public allState(0), Axis1(0, 1), Axis2(0, 1), Axis3(0, 1), Axis4(0)
    Public medication(1130)
    Public clients_county(0)
    Public clients_location(0)
    Private CtrlIDarray(0) As struCtrls
    Public race(0)
    Public clients_homewaiver(0), clients_reppayee(0), clients_bloodtype(0), clients_eyecolor(0), clients_haircolor(0), clients_vision(0), clients_hearing(0), clients_health(0)
    Public clients_seizure(0), clients_commlvle(0), clients_commmode(0), clients_commlvlr(0), clients_commodr(0), clients_mentfunc(0), clients_adapfunc(0), clients_mobility(0)
    Public clients_mobassist(0), clients_armhand(0), clients_vocaskills(0), clients_educalvl(0), clients_social(0), clients_transfer(0), clients_toilet(0), clients_eating(0)
    Public clients_meal(0), clients_bathing(0), clients_dressing(0), clients_grooming(0), language(0), clients_intakstat(0), clients_provision(0), bfrequency(0), bseverity(0)
    Public meds_route(0), ai_nature(0), ai_injur_severity(0), ai_injur_bodypart(0), ai_injur_injury(0), alldisc(0), allcounty(0), alldomans(0), enrollprogloc(0), enroll_status(0)
    Public progtypes(0), allmonth(0), provtypes(0), schedloc(0), meds_freq(0), meds_dosage(0), marry(0), allcats(0), allprov(0)
    Public MS_DEF_PROV As String
    Public PROV_RSA_FULL As Integer
    Public CRYPT_NEWKEYSET As Integer
    Public cacret As Integer
    Public ProviderContext As IntPtr
    Public demodanger As Date
    Public demoonly As Date
    Public helpvect As String
    Public multibhvplans As Boolean = False
    Public past As Boolean = False
    Public ins As Boolean = False
    Public clearspin As Boolean = False
    Public del As Boolean = False
    Public menume As Boolean = False
    Public criteriaprint As Char
    Public nestlevel = 0
    Public svonebrow As String = ""
    Public TrainObjKey As Integer = 0
    Public FromNCompLib As Boolean = False
    Public NotesToSignCount As Integer

    Public WPInchesFactor As Integer = 1200
    Public WPFontFactor As Integer = 16.66

    'Word ENUM's
    Public wdColumnBreak As Integer = 8
    Public wdOpenFormatAuto As Integer = 0
    Public wdWindowStateMaximize As Integer = 1
    Public wdWindowStateMinimize As Integer = 2
    Public wdWindowStateNormal As Integer = 0
    Public wdBorderBottom As Integer = -3
    Public wdBorderDistanceFromPageEdge As Integer = 1
    Public wdBorderDistanceFromText As Integer = 0
    Public wdBorderHorizontal As Integer = -5
    Public wdBorderLeft As Integer = -2
    Public wdBorderRight As Integer = -4
    Public wdBorderTop As Integer = -1
    Public wdBorderVertical As Integer = -6
    Public wdLineStyleNone As Integer = 0
    Public wdLineStyleSingle As Integer = 1
    Public wdLine As Integer = 5
    Public wdStory As Integer = 6
    Public wdExtend As Integer = 1
    Public wdCell As Integer = 12
    Public wdAlignParagraphCenter As Integer = 1
    Public wdAlignParagraphDistribute As Integer = 4
    Public wdAlignParagraphJustify As Integer = 3
    Public wdAlignParagraphLeft As Integer = 0
    Public wdAlignParagraphRight As Integer = 2
    Public wdAlignTabRight As Integer = 2
    Public wdSectionBreakContinuous As Integer = 3
    Public wdSectionBreakNextPage As Integer = 2
    Public wdPageBreak As Integer = 7
    Public wdCharacter As Integer = 1
    Public wdParagraph As Integer = 4
    Public wdVerticalPositionRelativeToPage As Integer = 6
    Public wdPreferredWidthPoints As Integer = 3
    Public wdToggle As Integer = 9999998
    Public wdSeekCurrentPageHeader As Integer = 9
    Public wdSeekCurrentPageFooter As Integer = 10
    Public wdSeekMainDocument As Integer = 0
    Public wdFieldPage As Integer = 33
    Public wdPrintView As Integer = 3
    Public wdPaneNone As Integer = 0
    Public wdLineStyleThinThickMedGap As Integer = 12
    Public wdLineWidth300pt As Integer = 24
    Public wdLineStyleDouble As Integer = 7
    Public wdLineWidth100pt As Integer = 8
    Public wdAlignParagraphJustified As Integer = 3
    Public vbTab As String = Chr(9)
    Public wdOrientLandscape As Integer = 1
    Public wdOrientPortrait As Integer = 0
    Public wdFieldEmpty As Integer = -1
    Public wdSendToNewDocument As Integer = 0
    Public wdDefaultFirstRecord As Integer = 1
    Public wdDefaultLastRecord As Integer = -16
    Public wdScreen As Integer = 7
    Public wdSection As Integer = 8
    Public wdFindContinue As Integer = 1
    Public wdReplaceAll As Integer = 2
    Public wdAlertsNone As Integer = 0
    Public wdMergeSubTypeOther As Integer = 0
    Public wdNormalView As Integer = 1
    Public wdOutlineView As Integer = 2
    Public wdColumn As Integer = 9
    Public wdRow As Integer = 10
    Public wdAdjustNone As Integer = 0
    Public wdHeightAuto As Integer = 0
    Public wdAlignRowLeft As Integer = 0
    Public wdCollapseStart As Integer = 1
    Public msoFalse As Integer = 0
    Public msoTrue As Integer = -1
    Public wdFalse As Integer = 0
    Public wdTrue As Integer = -1
    Public msoPictureAutomatic As Integer = 1
    Public wdWord9TableBehavior As Integer = 1
    Public wdAutoFitFixed As Integer = 0
    Public wdPrinterDefaultBin As Integer = 0
    Public wdSectionNewPage As Integer = 2
    Public wdAlignVerticalTop As Integer = 0
    Public wdGutterPosLeft As Integer = 0
    Public wdAlignTabCenter As Integer = 1
    Public wdTabLeaderSpaces As Integer = 0
    Public wdDoNotSaveChanges As Integer = 0
    Public TextToCheck As String = ""
    Public ControlBeingChecked As Control



    Public DisabledBackColor As System.Drawing.Color = Windows.Forms.Button.DefaultBackColor
    Public DisabledForeColor As System.Drawing.Color = System.Drawing.Color.DarkGray
    Public ActiveBackColor As System.Drawing.Color = System.Drawing.Color.White
    Public ActiveForeColor As System.Drawing.Color = System.Drawing.Color.Black


    ' #DEFINE MAX_INI_BUFFERSIzE 256
    '#DEFINE MAX_INI_ENUM_BUFFERSIzE 16000
    Public MAX_INI_BUFFERSIzE = 256
    Public MAX_INI_ENUM_BUFFERSIzE = 16000

    '*** Registry roots - You'll likely need these values in your programs
    '***                  so add them to FOXPRO.H or to each program that
    '***                  uses them.
    '#DEFINE HKEY_CLASSES_ROOT           -2147483648  && (( HKEY ) 0x80000000 )
    '#DEFINE HKEY_CURRENT_USER           -2147483647  && (( HKEY ) 0x80000001 )
    '#DEFINE HKEY_LOCAL_MACHINE          -2147483646  && (( HKEY ) 0x80000002 )
    '#DEFINE HKEY_USERS                  -2147483645  && (( HKEY ) 0x80000003 )
    Public HKEY_CLASSES_ROOT = -2147483648      ' (( HKEY ) 0x80000000 )
    Public HKEY_CURRENT_USER = -2147483647      ' (( HKEY ) 0x80000001 )
    Public HKEY_LOCAL_MACHINE = -2147483646     ' (( HKEY ) 0x80000002 )
    Public HKEY_USERS = -2147483645             ' (( HKEY ) 0x80000003 )

    '*** Success Flag
    '#DEFINE ERROR_SUCCESS               0
    Public ERROR_SUCCESS = 0

    '*** Registry Value types
    '#DEFINE REG_NONE					0    && Undefined Type (default)
    '#DEFINE REG_Sz						1	 && Regular Null Terminated String
    '#DEFINE REG_BINARY					3    && ??? (unimplemented) 
    '#DEFINE REG_DWORD					4    && Long Integer value
    '#DEFINE MULTI_Sz					7	 && Multiple Null Term Strings (not implemented)
    Public REG_NONE = 0                 ' Undefined Type (default)
    Public REG_Sz = 1                   ' Regular Null Terminated String
    Public REG_BINARY = 3               ' ??? (unimplemented) 
    Public REG_DWORD = 4                ' Long Integer value
    Public MULTI_Sz = 7                 ' Multiple Null Term Strings (not implemented)

    'external array CTRLRAY, SECURE, KEYTABLE1, ALIATABLE, TEMPTABLE, KEYTABLE2, ORDTABLE, TOG, MLCOUNT, RY, MYRAY, TABLEINFO
    'external array allnetusers, servray
    Public CTRLRAY(1), SECURE(1), KEYTABLE1(1), ALIATABLE(1), TEMPTABLE(1), KEYTABLE2(1), ORDTABLE(1), TOG(1), MLCOUNT(1), RY(1), MYRAY(1) ', TABLEINFO(1)
    Public allnetusers(1), servray(1)

    'Private Class WinApi
    'Public Const PROV_RSA_FULL As Integer = 1
    Public Const CRYPT_VERIFYCONTEXT As Integer = &HF0000000

    <DllImport("advapi32.dll")> _
    Public Function CryptAcquireContext(ByRef phProv As IntPtr, ByVal pszContainer As String, ByVal pszProvider As String, ByVal dwProvType As Integer, ByVal dwFlags As Integer) As Boolean
    End Function

    <DllImport("advapi32.dll")> _
    Public Function CryptReleaseContext(ByVal hProv As IntPtr, ByVal dwFlags As Integer) As Boolean
    End Function

    <DllImport("advapi32.dll")> _
    Public Function CryptGenRandom(ByVal hProv As IntPtr, ByVal dwLen As Integer, ByVal pbBuffer() As Byte) As Boolean
    End Function
    'Public Function RegOpenKey(ByVal nHKey As IntPtr, ByVal cSubKey As String, ByVal nHandle As IntPtr) As Integer
    <DllImport("advapi32.dll")> _
    Public Function RegOpenKey(ByVal nHKey As Integer, ByVal cSubKey As String, ByRef nHandle As Integer) As Integer
    End Function

    <DllImport("advapi32.dll")> _
    Public Function RegCreateKey(ByVal nHKey As IntPtr, ByVal cSubKey As String, ByVal nHandle As IntPtr) As Integer
    End Function
    'Public Function RegCloseKey(ByVal nHKey As IntPtr) As Integer
    <DllImport("advapi32.dll")> _
    Public Function RegCloseKey(ByVal nHKey As Integer) As Integer
    End Function

    <DllImport("Kernel32.dll")> _
    Public Function GetLastError() As Integer
    End Function

    <DllImport("advapi32.dll")> _
    Public Function CryptCreateHash(ByVal Provider As IntPtr, _
                                    ByVal Algorid As Integer, _
                                    ByVal keytohashwith As Integer, _
                                    ByVal flags As Integer, _
                                    ByRef hashout As Integer) As Integer
    End Function

    <DllImport("advapi32.dll")> _
    Public Function CryptHashData(ByVal HashHandle As Integer, ByRef Authkey As String, ByVal authkeylen As Integer, ByVal flags As Integer) As Integer
    End Function
    'Public Function CryptGetHashParam(ByVal HashHandle As Integer, ByVal Whichparam As Integer, ByRef HashResult As String, ByRef lenofhash As Integer, ByVal flags As Integer) As Integer
    <DllImport("advapi32.dll")> _
    Public Function CryptGetHashParam(ByVal HashHandle As Integer, ByVal Whichparam As Integer, ByRef HashResult As String, ByRef lenofhash As Integer, ByVal flags As Integer) As Integer
    End Function

    <DllImport("advapi32.dll")> _
    Public Function RegQueryValueEx(ByVal nHKey As Integer, ByVal lpszValueName As String, ByVal dwReserved As Integer, ByRef lpdwType As Integer, ByRef lpbData As String, ByRef lpcbData As Integer) As Integer
    End Function

    <DllImport("advapi32.dll")> _
    Public Function RegSetValueEx(ByVal nHKey As Integer, ByVal lpValueName As String, ByVal Reservved As Integer, ByVal dwType As Integer, ByVal lpData As String, ByVal cbData As Integer) As Integer
    End Function

    Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal pVolumeNameBuffer As StringBuilder, ByVal nVolumeNameSize As Integer, ByRef lpVolumeSerialNumber As Integer, ByRef lpMaximumComponentLength As Integer, ByRef lpFileSystemFlags As Integer, ByVal lpFileSystemNameBuffer As StringBuilder, ByVal nFileSystemNameSize As Integer) As Integer

    '<DllImport("Kernel32.dll")> _
    '    Public Function GetVolumeInformation(ByRef lpRootPathName As String, ByRef lpDiskIdNameBuffer As Byte(), ByVal nVolumeNameSize As Integer, ByRef lpDiskIdSerialNumber As Integer, ByRef lpMaximumComponentLength As IntPtr, ByRef lpFileSystemFlags As IntPtr, ByRef lpFileSystemNameBuffer As Byte(), ByVal nFileSystemNameSize As Integer) As Integer
    'End Function

    <DllImport("Kernel32.dll")> _
    Public Function GetWindowsDirectory(ByRef lpData As String, ByVal cbData As Integer) As Integer
    End Function
    'declare short getpublickey in cryptik4.dll string
    '<DllImport("cryptik4.dll")> _
    'Public Function getpublickey() As Single

    'End Function
    'declare short getpublickey in cryptik4.dll string
    <DllImport("cryptik4.dll")> _
    Public Function getpublickey() As Single

    End Function
    'declare long signdocument in cryptik4.dll string, long, string
    <DllImport("cryptik4.dll")> _
    Public Function signdocument() As Boolean

    End Function
    'declare short verifysignature in cryptik4.dll string, long, string, long, string, long
    <DllImport("cryptik4.dll")> _
    Public Function verifysignature(ByRef str As String, ByRef strlen As Integer, ByRef binky As String, ByRef binkylen As Integer, ByRef binsg As String, ByRef binsiglen As Integer) As Single
    End Function
    'declare long getpublickeybloblength in cryptik4.dll
    <DllImport("cryptik4.dll")> _
    Public Function getpublickeybloblength() As Double

    End Function
    'declare long getsignaturelength in cryptik4.dll
    <DllImport("cryptik4.dll")> _
    Public Function getsignaturelength() As Double

    End Function
    

    'Declare Integer GetVolumeInformation in Win32API String  @lpRootPathName          , ;
    '  String  @lpDiskIdNameBuffer      , ;
    '  Integer nVolumeNameSize          , ;
    '  Integer @lpDiskIdSerialNumber    , ;
    '  Integer @lpMaximumComponentLength, ;
    '  Integer @lpFileSystemFlags       , ;
    '  String  @lpFileSystemNameBuffer  , ;
    '  Integer nFileSystemNameSize

    'Declare integer GetWindowsDirectory in win32api string,integer

    'wc=GetWindowsDirectory(@mwinpath,129)

    'End Class

    Public Sub LoadArrays()
        'Get sysinfo values
        ReadSysinfo()

        LoadTableInfo()
        ' Load allclient array
        RebuildAllClient()
        ' Load allStaff array
        RebuildAllStaff()
        ' Load Domain array
        BuildDomainRay()
        If Not GoDirectlyToJail Then
            ' Get User's staff infomation
            GetUserStaffInfo()
            ' Load allassess array
            rebuildallassess()
            ' Load Picklist arrays
            RebuildPicklists()
            ' Load DSM Axis arrays
            ReAxis()
        End If
    End Sub
    Public Sub LoadTableInfo()
        Dim FileName As String
        Dim I As Integer
        Dim isoStore As IsolatedStorageFile
        isoStore = IsolatedStorageFile.GetStore(IsolatedStorageScope.User Or IsolatedStorageScope.Assembly Or IsolatedStorageScope.Domain Or IsolatedStorageScope.Roaming, Nothing, Nothing)
        '1. Determine if user logged in with SQL or Windows Authentification and build file name
        'If patchlog.IndexOf("NewTable_" + DatePart(DateInterval.Month, Now).ToString.Trim + "-" + DatePart(DateInterval.Day, Now).ToString.Trim + "-" + DatePart(DateInterval.Year, Now).ToString.Trim) >= 0 Then
        If patchlog.IndexOf("NewTable_" + System.Environment.UserName.Trim) < 0 Then
            LoadTableNamesAndKeys()
            RefreshRightsRay()
            '4. write file for next use
            Dim writer As StreamWriter
            Try
                FileName = "TableRights" & userstafky.ToString.Trim
                writer = New StreamWriter(New IsolatedStorageFileStream(FileName, FileMode.Create, isoStore))
                For I = 0 To TableInfo.GetUpperBound(0) 'tabledex
                    writer.WriteLine(TableInfo(I).TableName + "|" + TableInfo(I).TableKeyName + "|" + TableInfo(I).CanSelect.ToString.Trim + "|" + TableInfo(I).CanInsert.ToString.Trim + "|" + TableInfo(I).CanUpdate.ToString.Trim + "|" + TableInfo(I).CanDelete.ToString.Trim)
                Next
                writer.Close()
                Dim newpatchlog As String = ""
                newpatchlog = patchlog.Substring(0, patchlog.IndexOf("NewTable_" + DatePart(DateInterval.Month, Now).ToString.Trim + "-" + DatePart(DateInterval.Day, Now).ToString.Trim + "-" + DatePart(DateInterval.Year, Now).ToString.Trim))
                newpatchlog = newpatchlog + patchlog.Substring(patchlog.IndexOf("NewTable_" + DatePart(DateInterval.Month, Now).ToString.Trim + "-" + DatePart(DateInterval.Day, Now).ToString.Trim + "-" + DatePart(DateInterval.Year, Now).ToString.Trim) + 20)
                Dim oConn As New OdbcConnection(strconn)
                patchlog = patchlog + Chr(13) + Chr(10) + "NewTable_" + System.Environment.UserName.Trim
                Dim oAdapt As New OdbcCommand("UPDATE SYSINFO SET PATCHLOG='" + patchlog + "'", oConn)
                oAdapt.Connection.Open()
                oAdapt.ExecuteNonQuery()
            Catch ex2 As Exception
                writer.Close()
            End Try
        Else
            If "" <> odbcusername.Trim Then
                FileName = "TableRights" & userstafky.ToString.Trim
                '2. Attempt to read file
                Try
                    Dim reader As New StreamReader(New IsolatedStorageFileStream(FileName, FileMode.Open, isoStore))
                    'tabledex = 92
                    Dim BoolTxt As String
                    'For I = 1 To tabledex
                    I = 0
                    Dim txt As String
                    While reader.Peek > -1
                        'Do
                        ReDim Preserve TableInfo(I)
                        txt = reader.ReadLine
                        TableInfo(I).TableName = txt.Split("|")(0)
                        TableInfo(I).TableKeyName = txt.Split("|")(1)
                        BoolTxt = txt.Split("|")(2)
                        TableInfo(I).CanSelect = MkBool(BoolTxt)
                        BoolTxt = txt.Split("|")(3)
                        TableInfo(I).CanInsert = MkBool(BoolTxt)
                        BoolTxt = txt.Split("|")(4)
                        TableInfo(I).CanUpdate = MkBool(BoolTxt)
                        BoolTxt = txt.Split("|")(5)
                        TableInfo(I).CanDelete = MkBool(BoolTxt)
                        I = I + 1
                    End While
                    'Loop Until (txt Is Nothing)
                    tabledex = I
                    'Next
                    reader.Close()
                Catch ex As Exception
                    '3. If file not found, populate tableinfo array from SQL
                    LoadTableNamesAndKeys()
                    RefreshRightsRay()
                    '4. write file for next use
                    Dim writer As StreamWriter
                    Try
                        writer = New StreamWriter(New IsolatedStorageFileStream(FileName, FileMode.Create, isoStore))
                        For I = 0 To TableInfo.GetUpperBound(0) 'tabledex
                            writer.WriteLine(TableInfo(I).TableName + "|" + TableInfo(I).TableKeyName + "|" + TableInfo(I).CanSelect.ToString.Trim + "|" + TableInfo(I).CanInsert.ToString.Trim + "|" + TableInfo(I).CanUpdate.ToString.Trim + "|" + TableInfo(I).CanDelete.ToString.Trim)
                        Next
                        writer.Close()
                    Catch ex2 As Exception
                        writer.Close()
                    End Try
                End Try
            End If
        End If

    End Sub
    Public Sub LoadTableNamesAndKeys()
        ' Load Tablenames and Tablekeys arrays

        Dim oConn As New OdbcConnection(strconn)
        Dim tq As String
        Dim Kounter As Integer
        Try
            oConn.Open()
            oCmd = oConn.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        tq = "SELECT table_name, table_key_name FROM ppstables order by table_name"
        Dim daTableNames As New OdbcDataAdapter
        Dim dsTableNames As New DataSet
        Try
            oCmd.CommandText = tq
            daTableNames.SelectCommand = oCmd
            daTableNames.Fill(dsTableNames, "TableNames")
        Catch ex As Exception
            MsgBox("Error: Unable to access PPSTables " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PPSTables")
        End Try
        Dim t As Integer = 0
        If dsTableNames.Tables(0).Rows.Count > 0 Then
            ReDim TableNames(dsTableNames.Tables(0).Rows.Count - 1)
            For t = 0 To dsTableNames.Tables(0).Rows.Count - 1
                TableNames(t).TableName = dsTableNames.Tables(0).Rows(t)(0).Trim
                TableNames(t).TableKeyName = dsTableNames.Tables(0).Rows(t)(1).Trim
            Next
        Else
            ReDim TableNames(0)
            TableNames(0).TableName = ""
            TableNames(0).TableKeyName = ""
        End If
        dsTableNames.Clear()
        dsTableNames.Dispose()
        dsTableNames = Nothing
        daTableNames.Dispose()
        daTableNames = Nothing
        'LAST NUMBER USED IS....
        tabledex = TableNames.GetUpperBound(0)

    End Sub
    Public Sub RefreshRightsRay()
        Dim oConnection As New OdbcConnection(strconn)
        Dim roleroot As String
        Dim z As Integer
        getconn()
        roleroot = "PPSQLUser"
        ReDim TableInfo(TableNames.GetUpperBound(0))
        For z = 0 To TableNames.GetUpperBound(0) 'tabledex
            TableInfo(z).TableName = TableNames(z).TableName
            TableInfo(z).TableKeyName = TableNames(z).TableKeyName
            TableInfo(z).CanSelect = False
            TableInfo(z).CanInsert = False
            TableInfo(z).CanUpdate = False
            TableInfo(z).CanDelete = False
        Next
        If odbcusername.Trim.ToLower = "sa" Then
            For z = 0 To TableInfo.GetUpperBound(0) '1 To tabledex
                'TableInfo(z).TableName = TableNames(z).TableName
                'TableInfo(z).TableKeyName = TableNames(z).TableKeyName
                TableInfo(z).CanSelect = True
                TableInfo(z).CanInsert = True
                TableInfo(z).CanUpdate = True
                TableInfo(z).CanDelete = True
            Next
        ElseIf userissysadmin Then
            For z = 0 To TableInfo.GetUpperBound(0) '1 To tabledex
                'TableInfo(z).TableName = TableNames(z).TableName
                'TableInfo(z).TableKeyName = TableNames(z).TableKeyName
                TableInfo(z).CanSelect = True
                TableInfo(z).CanInsert = True
                TableInfo(z).CanUpdate = True
                TableInfo(z).CanDelete = True
            Next
        Else
            Dim daUsername As New OdbcDataAdapter
            Dim dsUsername As New DataSet
            Dim stbl, prv As String
            Dim foundtbl As Integer
            oCmd.CommandText = "SELECT TABLE_NAME, PRIVILEGE_TYPE FROM INFORMATION_SCHEMA.TABLE_PRIVILEGES WHERE GRANTEE='" + roleroot + userlevel.ToString.Trim + "' order by table_name"
            daUsername.SelectCommand = oCmd
            Try
                daUsername.Fill(dsUsername, "Username")
            Catch ex As Exception
                MsgBox("Error: Unable to select from INFORMATION_SCHEMA.TABLE_PRIVILEGES for GRANTEE = " & roleroot + userlevel.ToString.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Table Rights")
            End Try
            stbl = "....."
            foundtbl = 1
            z = 1
            If dsUsername.Tables("Username").Rows.Count > 0 Then
                Dim RowUsername As DataRow
                For Each RowUsername In dsUsername.Tables("Username").Rows
                    If "KEYSERVR" <> RowUsername("TABLE_NAME").Trim.toupper Then
                        For z = 0 To TableInfo.GetUpperBound(0) '1 To tabledex
                            If TableInfo(z).TableName.ToUpper = RowUsername("TABLE_NAME").Trim.toupper Then
                                prv = RowUsername("PRIVILEGE_TYPE").Trim
                                If prv.Trim.ToUpper = "SELECT" Then
                                    TableInfo(z).CanSelect = True
                                ElseIf prv.Trim.ToUpper = "INSERT" Then
                                    TableInfo(z).CanInsert = True
                                ElseIf prv.Trim.ToUpper = "UPDATE" Then
                                    TableInfo(z).CanUpdate = True
                                ElseIf prv.Trim.ToUpper = "DELETE" Then
                                    TableInfo(z).CanDelete = True
                                End If
                                Exit For
                            End If
                        Next
                    End If
                Next
            End If
            dsUsername.Clear()
            Dim gotarole As Boolean
            Dim UserRole As String
            gotarole = True
            Dim spRole As OdbcCommand
            spRole = New OdbcCommand
            spRole.CommandType = CommandType.StoredProcedure
            spRole.CommandText = "sp_helpuser '" + odbcusername.Trim + "'"
            spRole.Connection = oConnection
            Dim spRoleResults As OdbcDataReader 'SqlClient.SqlDataReader
            Dim spFound As Boolean
            spFound = True
            Try
                oConnection.Open()
                spRoleResults = spRole.ExecuteReader()
                z = 0
                'Determine how many records the datareader brought back
                While spRoleResults.Read()
                    z = z + 1
                End While
                spRoleResults.Close()
                If z > 0 Then
                    spRoleResults = spRole.ExecuteReader()
                    z = 0
                    While spRoleResults.Read()
                        UserRole = spRoleResults.Item(1)
                        oCmd.CommandText = "SELECT TABLE_NAME, PRIVILEGE_TYPE FROM INFORMATION_SCHEMA.TABLE_PRIVILEGES WHERE GRANTEE='" + UserRole.Trim + "' order by table_name"
                        daUsername.SelectCommand = oCmd
                        Try
                            daUsername.Fill(dsUsername, "Username")
                        Catch ex As Exception
                            MsgBox("Error: Unable to select from INFORMATION_SCHEMA.TABLE_PRIVILEGES for GRANTEE = " & UserRole.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Table Rights")
                        End Try
                        stbl = "....."
                        foundtbl = 1
                        z = 1
                        If dsUsername.Tables("Username").Rows.Count > 0 Then
                            Dim RowUsername As DataRow
                            For Each RowUsername In dsUsername.Tables("Username").Rows
                                For z = 1 To tabledex
                                    If TableInfo(z).TableName.ToUpper.Trim = RowUsername("TABLE_NAME").toupper.Trim Then
                                        prv = RowUsername("PRIVILEGE_TYPE").Trim
                                        If prv = "SELECT" Then
                                            TableInfo(z).CanSelect = True
                                        ElseIf prv = "INSERT" Then
                                            TableInfo(z).CanInsert = True
                                        ElseIf prv = "UPDATE" Then
                                            TableInfo(z).CanUpdate = True
                                        ElseIf prv = "DELETE" Then
                                            TableInfo(z).CanDelete = True
                                        End If
                                        Exit For
                                    End If
                                Next
                            Next
                            dsUsername.Clear()
                        End If
                    End While
                    spRoleResults.Close()
                End If
            Catch ex As Exception
                spFound = False
            End Try
        End If
        dropconn(oConnection)


    End Sub
    Public Sub rebuildallassess()
        Dim oConnection As New OdbcConnection(strconn)
        Dim gotAllAssess As Boolean
        getconn()
        ReDim allAssess(0)
        allAssess(0).Assessment = ""
        allAssess(0).AssessKey = 0
        gotAllAssess = False
        If permitted("ASSESSMENTS", "SELECT") Then
            gotAllAssess = True
            Dim daAssess As New OdbcDataAdapter
            Dim dsAssess As New DataSet
            oCmd.CommandText = "select title,assessment_key from assessments where (select top 1 assessment_key from assess_section where assess_section.assessment_key=assessments.assessment_key) is not null"
            daAssess.SelectCommand = oCmd
            Try
                daAssess.Fill(dsAssess, "assess")
            Catch ex As Exception
                MsgBox("Error: Unable to select from assessments table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select assessments")
            End Try
            If dsAssess.Tables("assess").Rows.Count > 0 Then
                'Dim RowAssess As DataRow
                ReDim allAssess(dsAssess.Tables("assess").Rows.Count - 1)
                Dim y As Integer
                y = 0
                'For Each RowAssess In dsAssess.Tables("assess").Rows
                For y = 0 To dsAssess.Tables(0).Rows.Count - 1
                    'allAssess(y).Assessment = RowAssess("title").ToString.Trim
                    'allAssess(y).AssessKey = RowAssess("assessment_key")
                    allAssess(y).Assessment = dsAssess.Tables(0).Rows(y)(0).ToString.Trim
                    allAssess(y).AssessKey = dsAssess.Tables(0).Rows(y)(1)
                Next
            End If
        End If
        dropconn(oConnection)
    End Sub
    Public Sub ReadSysinfo()
        Dim oConnection As New OdbcConnection(strconn)
        getconn()
        Dim daSysInfo As New OdbcDataAdapter
        Dim dsSysInfo As New DataSet
        Dim Hreviewtyps As String = ""
        Dim Hrevprefixs As String = ""
        oCmd.CommandText = "select noclient, altcliname, progplannm, keep_open, reviewtyps, revprefixs, blocksign, minpasslen, agencyname, advansecur, prefer_wp, usecriteri, criteriaprint, patchlog, nodupobj, usecensus, requsernam, procodefil, customcode, visioname1, visioname2, visioname3, visioname4, visioname5, visioname6, visioname7, visioname8, hds_compat from sysinfo"
        daSysInfo.SelectCommand = oCmd
        Try
            daSysInfo.Fill(dsSysInfo, "sysinfo")
        Catch ex As Exception
            MsgBox("Error: Unable to select from sysinfo table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select SysInfo")
        End Try
        If dsSysInfo.Tables("sysinfo").Rows.Count > 0 Then
            Dim RowSysInfo As DataRow
            For Each RowSysInfo In dsSysInfo.Tables("sysinfo").Rows
                prefer_wp = RowSysInfo("prefer_wp")
                aname = RowSysInfo("agencyname").ToString.Trim
                thisagency = RowSysInfo("agencyname").ToString.Trim
                altcli = RowSysInfo("altcliname").ToString.Trim
                nocli = RowSysInfo("noclient").ToString.Trim
                plannm = RowSysInfo("progplannm").ToString.Trim
                KeepOpen = RowSysInfo("keep_open")
                mblocksign = RowSysInfo("blocksign")
                minpasslen = RowSysInfo("minpasslen")
                advansecur = RowSysInfo("advansecur")
                usecriteria = RowSysInfo("usecriteri")
                criteriaprint = RowSysInfo("criteriaprint")
                patchlog = RowSysInfo("patchlog")
                Hreviewtyps = RowSysInfo("reviewtyps")
                Hrevprefixs = RowSysInfo("revprefixs")
                nodupobjno = RowSysInfo("nodupobj")
                usecensus = RowSysInfo("usecensus")
                norequser = RowSysInfo("requsernam")
                m_procodefil = RowSysInfo("procodefil").ToString.Trim
                CustomCode = RowSysInfo("customcode").ToString.Trim
                CompatMode = RowSysInfo("hds_compat").ToString.Trim
                visioname1 = RowSysInfo("visioname1").ToString.Trim
                visioname2 = RowSysInfo("visioname2").ToString.Trim
                visioname3 = RowSysInfo("visioname3").ToString.Trim
                visioname4 = RowSysInfo("visioname4").ToString.Trim
                visioname5 = RowSysInfo("visioname5").ToString.Trim
                visioname6 = RowSysInfo("visioname6").ToString.Trim
                visioname7 = RowSysInfo("visioname7").ToString.Trim
                visioname8 = RowSysInfo("visioname8").ToString.Trim
            Next
        End If
        glCustomWRC = False
        glCustomGIMN = False
        glCustomBos = False
        If aname.ToLower.IndexOf("glenwood") > 0 Or aname.ToLower.IndexOf("woodward") >= 0 Then
            glCustomWRC = True
        ElseIf aname.ToLower.IndexOf("habilitative services, inc.") >= 0 Or _
               aname.ToLower.IndexOf("residential advantages, inc.") >= 0 Or _
               aname.ToLower.IndexOf("home for creative living, inc.") >= 0 Or _
               aname.ToLower.IndexOf("home for creative living") >= 0 Or _
               aname.ToLower.IndexOf("preferred residential lifestyles, inc.") >= 0 Then
            glCustomGIMN = True
        ElseIf aname.ToLower.IndexOf("boswell") >= 0 Then
            glCustomBos = True
        End If

        glCustomCalif = CustomCode = "CALIFORNIA"
        glcustomBrass = CustomCode = "CCCPCK"
        glCustomDPI = CustomCode = "MO_DPI"
        glCustomFLARCNC = CustomCode = "FL_ARC_NC"
        glCustomSPARC = CustomCode = "IL_SPARC"


        GoDirectlyToJail = False
        Dim lastexp As Date
        lastexp = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'Now - DatePart(DateInterval.Day, Now) 'day(date())
        'do while mod(month(lastexp),3)<>0
        Do While Decimal.Remainder(Month(lastexp), 3) <> 0
            lastexp = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, lastexp) * -1, lastexp) 'lastexp - DatePart(DateInterval.Day, lastexp)
        Loop
        Dim nextexp(2)
        nextexp(0) = DateAdd(DateInterval.Day, 100, lastexp) 'lastexp + DateAdd(DateInterval.Day, 100)
        nextexp(0) = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, nextexp(0)) * -1, nextexp(0)) 'nextexp(0) - DatePart(DateInterval.Day, nextexp(0))
        nextexp(1) = DateAdd(DateInterval.Day, 100, nextexp(0)) 'nextexp(1) + 100
        nextexp(1) = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, nextexp(1)) * -1, nextexp(1)) 'nextexp(2)-day(nextexp[2])
        nextexp(2) = DateAdd(DateInterval.Day, 100, nextexp(1)) 'nextexp(2) + 100
        nextexp(2) = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, nextexp(2)) * -1, nextexp(2)) 'nextexp(3)-day(nextexp[3])

        Dim mwinpath As String
        Dim whatdrive As String
        Dim wc As Integer
        mwinpath = Environment.GetEnvironmentVariable("SystemRoot")
        'wc = GetWindowsDirectory(mwinpath, 129)
        'If subs(mwinpath, 2, 2) = ":\" Then
        If mwinpath.Substring(1, 2) = ":\" Then
            'whatdrive = subs(mwinpath, 1, 3)
            whatdrive = mwinpath.Substring(0, 3)
        Else
            whatdrive = ""
        End If
        Dim volname As String
        Dim volsize As Integer = 0
        volsize = 3
        Dim volserial As Double = 0
        Dim maxnamelen As IntPtr = IntPtr.Zero
        Dim volflags As IntPtr = IntPtr.Zero
        Dim volfilesys As Byte()
        Dim volfilesyslen As Integer = 255
        Dim volret As Integer
        Dim myAscii As New ASCIIEncoding

        'GetDriveName parameter
        Dim m_strDrive As String

        ' GetVolumeInformation parameters
        Dim m_strVolumeNameBuffer As String
        Dim m_iSerialNumber As Integer
        Dim m_iMaxFileNameLength As Integer
        Dim m_iFileSystemFlags As Integer
        Dim m_strFileSystemName As String

        'GetDiskFreeSpace parameters
        Dim m_lFreeBytes As Long
        Dim m_lTotalBytes As Long

        m_strDrive = whatdrive

        Dim sbVolumeName As New StringBuilder(256)
        Dim sbSystemName As New StringBuilder(256)
        Dim iRes As Integer
        iRes = GetVolumeInformation(whatdrive, sbVolumeName, _
                                       sbVolumeName.Capacity, m_iSerialNumber, _
                                        m_iMaxFileNameLength, m_iFileSystemFlags, _
                                        sbSystemName, sbSystemName.Capacity)
        If iRes > 0 Then
            volname = sbVolumeName.ToString()
            m_strFileSystemName = sbSystemName.ToString()
        End If


        'volname = myAscii.GetBytes(Space(255))
        'volfilesys = myAscii.GetBytes(Space(255))
        'Try
        'volret = GetVolumeInformation(whatdrive, volname, volsize, volserial, maxnamelen, volflags, volfilesys, volfilesyslen)
        'Catch ex As Exception
        'MsgBox("Error: " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly)
        'End Try
        If Not lDebug Then
            volserial = m_iSerialNumber
            If volserial < 0 Then
                volserial = volserial + (2 ^ 32)
            End If
            If Not checkauthkey("PPS EE Full License" + volserial.ToString.Trim) Then
                If checkauthkey("PPS EE Limited License16" + volserial.ToString.Trim) Then
                    clilimit = 16
                    furtherdesc = "Group Home Version"
                Else
                    If checkauthkey("PPS EE Limited License40" + volserial.ToString.Trim) Then
                        clilimit = 40
                    Else
                        If checkauthkey("PPS EE Limited License100" + volserial.ToString.Trim) Then
                            clilimit = 100
                        Else
                            If checkauthkey("PPS EE Time Limited License" + nextexp(0).ToString + volserial.ToString.Trim) Then
                                demoonly = nextexp(0)
                                demodanger = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, demoonly), demoonly) 'demoonly - Day(demoonly)
                                furtherdesc = "Time Limited Version expires " + demoonly.ToString
                            Else
                                If checkauthkey("PPS EE Time Limited License" + nextexp(1).ToString + volserial.ToString.Trim) Then
                                    demoonly = nextexp(1)
                                    demodanger = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, demoonly), demoonly) 'demoonly - Day(demoonly)
                                    furtherdesc = "Time Limited Version expires " + demoonly.ToString
                                Else
                                    If checkauthkey("PPS EE Time Limited License" + nextexp(2).ToString + volserial.ToString.Trim) Then
                                        demoonly = nextexp(2)
                                        demodanger = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, demoonly), demoonly) 'demoonly - Day(demoonly)
                                        furtherdesc = "Time Limited Version expires " + demoonly.ToString
                                    Else
                                        If checkauthkey("PPS EE Time Limited License" + lastexp.ToString + volserial.ToString.Trim) Then
                                            MsgBox("Your Personal Planning System Time Limited Version has expired.  Please contact Habilitation Software for assistance.", MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                                            GoDirectlyToJail = True
                                            'on shutdown
                                            'quit()

                                        Else
                                            MsgBox("No valid authorization key found.  Make sure the software has been installed on this computer, then please contact Habilitation Software for assistance if needed.", MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                                            GoDirectlyToJail = True
                                            'on shutdown
                                            'quit()
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
            If "" <> Hreviewtyps.Trim Then
                reviewtyps = Hreviewtyps.Split(";")
                reviewtypcount = reviewtyps.GetUpperBound(0) + 1
                'do while ';'$workstr
                '              reviewtypcount = reviewtypcount + 1
                '  declare reviewtypes[reviewtypcount]
                '  reviewtypes[reviewtypcount]=subs(workstr,1,at(';',workstr)-1)
                '  workstr=subs(workstr,at(';',workstr)+1)
                '              enddo()
                '              reviewtypcount = reviewtypcount + 1
                'declare reviewtypes[reviewtypcount]
                '              reviewtypes([reviewtypcount] = workstr)
            Else
                reviewtypcount = 0
            End If
            If "" <> Hrevprefixs.Trim Then
                reviewprefixes = Hrevprefixs.Split(";")
                revprefixcount = reviewprefixes.GetUpperBound(0) + 1
            Else
                revprefixcount = 0
            End If
            '      If "" <> oAgency.fields("revprefixs").value Then
            '          workstr = oAgency.fields("revprefixs").value
            'do while ';'$workstr
            '              revprefixcount = revprefixcount + 1
            '  declare reviewprefixes[revprefixcount]
            '  reviewprefixes[revprefixcount]=subs(workstr,1,at(';',workstr)-1)
            '  workstr=subs(workstr,at(';',workstr)+1)
            '              enddo()
            '              revprefixcount = revprefixcount + 1
            'declare reviewprefixes[revprefixcount]
            '              reviewprefixes([revprefixcount] = workstr)

            '*--< Check for EZClaim in registry, and get database name.
            Dim rc As Integer
            rc = CheckEZClaim(strEZClaimDataBase)
            If rc = 0 Then
                '*    msg = "EZClaim Access DataBase return name is '" + strEZClaimDataBase +"'."  && Development/Debug
                '*    timedmessage(msg)                                                            && Development/Debug
                gbImplementBilling = True
            ElseIf rc = 1 Then
                Dim wa As String = ""
                '*    timedmessage("CheckEZClaim(1): Did not find EZClaim in this registry.")         && Development/Debug
            ElseIf rc = -1 Then
                MsgBox("CheckEZClaim(-1): Failure to find EZClaim Access Database.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            ElseIf rc = -2 Then
                MsgBox("CheckEZClaim(-2): Failure to open key with database name.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            ElseIf rc = -3 Then
                MsgBox("CheckEZClaim(-3): Failure to locate EZClaim Access DB on disk.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            Else
                MsgBox("CheckEZClaim(??): Unknown error.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End If

            '*--< If we found EZClaim, find server if there is one.

            If rc >= 0 Then  '&& was rc >= 0
                Dim rc2 As Integer
                rc2 = CheckBillingServer(strEZClaimDataBase, strEZClaimServer)
                If rc2 = 0 Then
                    '*      msg = "EZClaim Server found is '" + strEZClaimServer +"'."                  && Development/Debug
                    '*      timedmessage(msg)                                                           && Development/Debug
                    gbHaveEZClaimServer = True
                    gbImplementBilling = True    '&& True above if EZClaim on current machine, but set here if have server
                ElseIf rc2 = 1 Then
                    '*    timedmessage("CheckBillingServer(1): Did not find EZClaim in this registry.") && Development/Debug
                ElseIf rc = 1 Then
                    '*    timedmessage("CheckBillingServer(1): Did not find EZClaim in this registry.") && Development/Debug
                ElseIf rc2 = -1 Then
                    MsgBox("CheckBillingServer(-1): Failure to find EZClaim Access Database.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                ElseIf rc2 = -2 Then
                    MsgBox("CheckBillingServer(-2): Failure to open key with database name.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                ElseIf rc2 = -3 Then
                    MsgBox("CheckBillingServer(-3): Failure to locate EZClaim Access DB on disk.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                ElseIf rc2 = -5 Then
                    MsgBox("CheckBillingServer(-5): Test SQL Statement failed to complete.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                Else
                    MsgBox("CheckBillingServer(??): Unknown error.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End If
            End If
            strEZClaimServer = strEZClaimServer.ToUpper      '&& Ensure this is in uppercase for SQL server.

            '*--< Check for authorization to update DB Documentation tables.
            gbHaveDBDoc = CheckDBDocumentation()

            '*--< Check for use of Census module.
            gbHaveCensus = CheckCensus()

            FindWordProcessor()

    End Sub
    Public Sub GetUserStaffInfo()
        Dim daStaff As New OdbcDataAdapter
        Dim dsStaff As New DataSet
        Dim osq As String = ""
        Dim odbcuname2 As String = ""
        oCmd.CommandText = "EXEC mystaffdata"
        daStaff.SelectCommand = oCmd
        Try
            daStaff.Fill(dsStaff, "staff")
        Catch ex As Exception
            If "" = odbcusername.Trim Then
                odbcuname2 = Environment.MachineName.Substring(Environment.MachineName.IndexOf("#") + 2, Environment.MachineName.Length - (Environment.MachineName.IndexOf("#") + 1)) 'subs(sys(0), at("#", sys(0)) + 2)
            Else
                odbcuname2 = odbcusername
            End If
            osq = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, llast, ffirst, middle, security, staff_key, location, mygroup, allrights, supres_chanobj, lastcli, viewpage1, viewpage2, viewpage3, viewpage4, viewpage5, viewpage7, viewpage8, "
            osq = osq + "viewvision, sorevhist from staff where upper(rtrim(username)) = '" + odbcuname2.ToUpper.Trim + "'"
            oCmd.CommandText = osq
            daStaff.SelectCommand = oCmd
            Try
                daStaff.Fill(dsStaff, "staff")
            Catch ex2 As Exception
                osq = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, llast, ffirst, middle, security, staff_key, location, mygroup, allrights, supres_chanobj, lastcli, viewpage1, viewpage2, viewpage3, viewpage4, viewpage5, viewpage7, viewpage8, "
                osq = osq + "viewvision from staff where upper(rtrim(username)) = '" + odbcuname2.ToUpper.Trim + "'"
                oCmd.CommandText = osq
                daStaff.SelectCommand = oCmd
                Try
                    daStaff.Fill(dsStaff, "staff")
                Catch ex3 As Exception
                    MsgBox("Error! Unable to locate Staff Record for this user.  Please Contact your System Administrator", MsgBoxStyle.Critical + MsgBoxStyle.OKOnly, "Error Reading Staff")
                    GoDirectlyToJail = True
                    bailpps = True
                End Try
            End Try
        End Try
        If Not bailpps Then
            If dsStaff.Tables("staff").Rows.Count > 0 Then
                Dim StaffRow As DataRow
                For Each StaffRow In dsStaff.Tables("staff").Rows
                    userlast = StaffRow("llast").trim
                    userfirst = StaffRow("ffirst").trim
                    usermiddle = StaffRow("middle").trim
                    userlevel = StaffRow("security")
                    userloc = StaffRow("location").trim
                    usergroup = StaffRow("mygroup")
                    userallrig = StaffRow("allrights")
                    userstafky = StaffRow("staff_key")
                    mviewpage1 = StaffRow("viewpage1")
                    mviewpage2 = StaffRow("viewpage2")
                    mviewpage3 = StaffRow("viewpage3")
                    mviewpage4 = StaffRow("viewpage4")
                    mviewpage5 = StaffRow("viewpage5")
                    mviewpage7 = StaffRow("viewpage7")
                    mviewpage8 = StaffRow("viewpage8")
                    mviewvision = StaffRow("viewvision")
                    usersorevhist = StaffRow("sorevhist")
                    If KeepOpen Then
                        If StaffRow("lastcli") > 0 Then
                            openclikey = StaffRow("lastcli")
                            preopencli = True
                        End If
                        If preopencli Then
                            Dim cq As String
                            'If VarType(p_openclikey) = "C" Then
                            '    oClients.Open("select lname, fname, mname, clientno, picture, pictureext, sex, client_key from clients where rtrim(clientno) = '" + Trim(p_openclikey) + "'", , 1, 3)
                            'Else
                            cq = "select lname, fname, mname, clientno, picture, pictureext, sex, client_key from clients where client_key = " + openclikey.ToString.Trim
                            oCmd.CommandText = cq
                            daStaff.SelectCommand = oCmd
                            Try
                                daStaff.Fill(dsStaff, "client")
                            Catch ex3 As Exception
                                MsgBox("Error! Unable to locate client Record for client_key = " + openclikey.ToString.Trim, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly, "Error Reading Staff")
                                preopencli = False
                            End Try
                            'End If
                            If dsStaff.Tables("client").Rows.Count > 0 Then
                                Dim CliRow As DataRow
                                Dim oq As String = ""
                                For Each CliRow In dsStaff.Tables("client").Rows
                                    openlast = CliRow("lname").trim
                                    openfirst = CliRow("fname").trim
                                    openmiddle = CliRow("mname").trim
                                    openclino = CliRow("clientno").trim
                                    opengender = CliRow("sex").substring(0, 1) ' Left(alltrim(oClients.fields("sex").value), 1)
                                    openclikey = CliRow("client_key")
                                    oq = "select objno, progtitle, obj_key from objectiv where client_key = " + openclikey.ToString.Trim + " order by objno"
                                    oCmd.CommandText = oq
                                    daStaff.SelectCommand = oCmd
                                    Try
                                        daStaff.Fill(dsStaff, "objectiv")
                                    Catch ex As Exception
                                        ReDim OpenObj(0)
                                        OpenObj(0).OpenObjKey = 0
                                        OpenObj(0).OpenObjNo = ""
                                        OpenObj(0).OpenObjName = ""
                                    End Try
                                    If dsStaff.Tables("objectiv").Rows.Count > 0 Then
                                        Dim ObjRow As DataRow
                                        ReDim OpenObj(dsStaff.Tables("objectiv").Rows.Count - 1)
                                        Dim u As Integer = 0
                                        'For Each ObjRow In dsStaff.Tables("objectiv").Rows
                                        '    OpenObj(u).OpenObjKey = ObjRow("obj_key")
                                        '    OpenObj(u).OpenObjNo = ObjRow("objno").trim
                                        '    OpenObj(u).OpenObjName = ObjRow("progtitle").trim
                                        '    u = u + 1
                                        'Next
                                        For u = 0 To dsStaff.Tables("objectiv").Rows.Count - 1
                                            OpenObj(u).OpenObjKey = dsStaff.Tables("objectiv").Rows(u)(2)
                                            OpenObj(u).OpenObjNo = dsStaff.Tables("objectiv").Rows(u)(0).Trim
                                            OpenObj(u).OpenObjName = dsStaff.Tables("objectiv").Rows(u)(1).Trim
                                        Next

                                    Else
                                        ReDim OpenObj(0)
                                        OpenObj(0).OpenObjKey = 0
                                        OpenObj(0).OpenObjNo = ""
                                        OpenObj(0).OpenObjName = ""
                                    End If
                                    'oStream = CreateObject("adodb.stream")
                                    'oStream.Type = 1
                                    'oStream.Open()
                                    'oStream.Write(oClients.fields("picture"))
                                    'tempname = "temp" + LTrim(Str(openclikey, 15))
                                    'tempname = tempname + oClients.fields("pictureext").value
                                    'If oStream.Size > 0 Then
                                    '    Erase (tempname)
                                    '    oStream.SaveToFile(tempname)
                                    'End If
                                    'openpicture = tempname
                                Next
                            End If
                        End If
                        If openclikey > 0 Then
                            '_SCREEN.Caption="The Personal Planning System - "+trim(odbcdatabase)+": "+trim(openfirst)+trim(' '+openmiddle)+' '+trim(openlast)
                        End If
                    Else
                    End If
                Next
            End If
            If Trim(odbcusername) = "sa" Or "" = odbcusername.Trim Then
                userlast = "Administrator"
                userfirst = "System"
                UserIsSysAdmin = True
                usermiddle = ""
                userlevel = 5
                userloc = ""
                usergroup = 5
                userallrig = True
                userstafky = 0
                bailpps = False
            End If
        End If

    End Sub

    Public Sub BuildDomainRay()
        Dim oConnection As New OdbcConnection(strconn)
        getconn()
        Dim daDomList As New OdbcDataAdapter
        Dim dsDomList As New DataSet
        oCmd.CommandText = "select distinct domainn from proglib"
        daDomList.SelectCommand = oCmd
        Try
            daDomList.Fill(dsDomList, "proglib")
        Catch ex As Exception
            MsgBox("Error: Unable to select distinct domainn from proglib " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Proglib")
        End Try
        If dsDomList.Tables("proglib").Rows.Count > 0 Then
            Dim RowDom As DataRow
            Dim y As Integer
            y = 0
            ReDim alldomain(dsDomList.Tables("proglib").Rows.Count - 1)
            'For Each RowDom In dsDomList.Tables("proglib").Rows
            '    alldomain(y) = RowDom("domainn").ToString.Trim
            'Next
            For y = 0 To dsDomList.Tables(0).Rows.Count - 1
                alldomain(y) = dsDomList.Tables(0).Rows(y)(0)
            Next
        Else
            alldomain(0) = ""
        End If
    End Sub
    Public Sub RebuildAllStaff()
        Dim oConnection As New OdbcConnection(strconn)
        'Dim SqlConnection1 As New SqlConnection(strconn)
        Dim tq As String
        getconn()
        If listoldstaff Then
            Dim AllStaffsp As OdbcCommand
            AllStaffsp = New OdbcCommand
            AllStaffsp.CommandType = CommandType.StoredProcedure
            AllStaffsp.CommandText = "allstafflist"
            'AllStaffsp.Connection = SqlConnection1
            AllStaffsp.Connection = oConnection
            Dim AllStaffResults As OdbcDataReader 'SqlClient.SqlDataReader
            Dim spFound As Boolean
            spFound = True
            Try
                'SqlConnection1.Open()
                oConnection.Open()
                AllStaffResults = AllStaffsp.ExecuteReader()
                Dim z As Integer
                z = 0
                'Determine how many records the datareader brought back
                While AllStaffResults.Read()
                    z = z + 1
                End While
                AllStaffResults.Close()
                AllStaffResults = AllStaffsp.ExecuteReader()
                'ReDim allStaff(z, AllStaffResults.FieldCount - 1)
                ReDim allStaff(z)
                z = 0
                While AllStaffResults.Read()
                    Dim i As Integer = 0
                    'For i = 0 To AllStaffResults.FieldCount - 1
                    '    allStaff(z, i) = AllStaffResults.Item(i)
                    'Next
                    allStaff(z).StaffName = AllStaffResults.Item(0)
                    allStaff(z).StaffKey = AllStaffResults.Item(1)
                    z = z + 1
                End While
                AllStaffResults.Close()
            Catch ex As Exception
                spFound = False
                Dim daStaffList As New OdbcDataAdapter
                Dim dsStaffList As New DataSet
                oCmd.CommandText = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, staff_key from staff"
                daStaffList.SelectCommand = oCmd
                Try
                    daStaffList.Fill(dsStaffList, "Staff")
                    If dsStaffList.Tables("Staff").Rows.Count > 0 Then
                        Dim RowStaff As DataRow
                        Dim y As Integer
                        y = 0
                        ReDim allStaff(dsStaffList.Tables("Staff").Rows.Count - 1)
                        For Each RowStaff In dsStaffList.Tables("Staff").Rows
                            allStaff(y).StaffName = RowStaff("staffull").ToString.Trim
                            allStaff(y).StaffKey = RowStaff("staff_key")
                        Next
                    Else
                        ReDim allStaff(0)
                        allStaff(0).StaffName = ""
                        allStaff(0).StaffKey = 0
                    End If
                Catch ex1 As Exception
                    MsgBox("Error: Unable to access staff table " & ex1.Message & ": " & ex1.Source, MsgBoxStyle.OKOnly, "Select Staff")
                End Try
                'Finally
                'SqlConnection1.Close()
            End Try
        Else

            'Dim AllStaffsp As SqlClient.SqlCommand
            Dim AllStaffsp As OdbcCommand
            'AllStaffsp = New SqlClient.SqlCommand
            AllStaffsp = New OdbcCommand
            AllStaffsp.CommandType = CommandType.StoredProcedure
            AllStaffsp.CommandText = "newstafflist"
            'AllStaffsp.Connection = SqlConnection1
            AllStaffsp.Connection = oConnection
            Dim AllStaffResults As OdbcDataReader 'SqlClient.SqlDataReader
            Try
                'SqlConnection1.Open()
                oConnection.Open()
                AllStaffResults = AllStaffsp.ExecuteReader()
                Dim z As Integer
                z = 0
                'Determine how many records the datareader brought back
                While AllStaffResults.Read()
                    z = z + 1
                End While
                AllStaffResults.Close()
                AllStaffResults = AllStaffsp.ExecuteReader()
                'ReDim allStaff(z - 1, AllStaffResults.FieldCount - 1)
                ReDim allStaff(z - 1)
                z = 0
                While AllStaffResults.Read()
                    Dim i As Integer = 0
                    'For i = 0 To AllStaffResults.FieldCount - 1
                    '    allStaff(z, i) = AllStaffResults.Item(i)
                    'Next
                    allStaff(z).StaffName = AllStaffResults.Item(0)
                    allStaff(z).StaffKey = AllStaffResults.Item(1)
                    z = z + 1
                End While
                AllStaffResults.Close()
            Catch ex As Exception
                Dim daStaffList As New OdbcDataAdapter
                Dim dsStaffList As New DataSet
                oCmd.CommandText = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, staff_key from staff where staff.is_current=1"
                daStaffList.SelectCommand = oCmd
                Try
                    daStaffList.Fill(dsStaffList, "Staff")
                    If dsStaffList.Tables("Staff").Rows.Count > 0 Then
                        Dim RowStaff As DataRow
                        Dim y As Integer
                        y = 0
                        'ReDim allStaff(dsStaffList.Tables("Staff").Rows.Count - 1, 1)
                        ReDim allStaff(dsStaffList.Tables("Staff").Rows.Count - 1)
                        For Each RowStaff In dsStaffList.Tables("Staff").Rows
                            allStaff(y).StaffName = RowStaff("staffull").ToString.Trim
                            allStaff(y).StaffKey = RowStaff("staff_key")
                        Next
                    Else
                        ReDim allStaff(0)
                        allStaff(0).StaffName = ""
                        allStaff(0).StaffKey = 0
                    End If
                Catch ex1 As Exception
                    MsgBox("Error: Unable to access staff table " & ex1.Message & ": " & ex1.Source, MsgBoxStyle.OKOnly, "Select Staff")
                End Try
                'Finally
                '   SqlConnection1.Close()
            End Try
        End If
        dropconn(oConnection)

    End Sub
    Public Sub medFill()
        medication(0) = "A/T/S"
        medication(1) = "Accupril"
        medication(2) = "Accutane"
        medication(3) = "Acebutolol hydrochloride"
        medication(4) = "Acetaminophen"
        medication(5) = "Acetazolamide"
        medication(6) = "Acetic acid"
        medication(7) = "Acetophenazine"
        medication(8) = "Acetylpheneturide"
        medication(9) = "Acetylsalicylic acid"
        medication(10) = "Achromycin V Capsules"
        medication(11) = "Aci-Jel"
        medication(12) = "Aclovate"
        medication(13) = "Acrivastine"
        medication(14) = "Actigall"
        medication(15) = "Acutrim"
        medication(16) = "Acyclovir"
        medication(17) = "Adalat"
        medication(18) = "Adapin"
        medication(19) = "Advil"
        medication(20) = "AeroBid"
        medication(21) = "AeroBid-M"
        medication(22) = "Albuterol sulfate"
        medication(23) = "Alclometasone dipropionate"
        medication(24) = "Aldactazide"
        medication(25) = "Aldactone"
        medication(26) = "Aldomet"
        medication(27) = "Allopurinol"
        medication(28) = "Alprazolam"
        medication(29) = "Altace"
        medication(30) = "Alupent"
        medication(31) = "Ambien"
        medication(32) = "Amcinonide"
        medication(33) = "Amitriptyline hydrochloride"
        medication(34) = "Amitripyline"
        medication(35) = "Amlodipine besylate"
        medication(36) = "Amobarbital"
        medication(37) = "Amoxapine"
        medication(38) = "Amoxicillin"
        medication(39) = "Amoxil"
        medication(40) = "Amphetamine"
        medication(41) = "Ampicillin"
        medication(42) = "Amytal"
        medication(43) = "Anafranil"
        medication(44) = "Anaprox"
        medication(45) = "Anaspaz"
        medication(46) = "Android"
        medication(47) = "Anexsia"
        medication(48) = "Anolor 300"
        medication(49) = "Ansaid"
        medication(50) = "Antacids"
        medication(51) = "Antivert"
        medication(52) = "Anusol-HC"
        medication(53) = "Armour Thyroid"
        medication(54) = "Artane"
        medication(55) = "Asacol"
        medication(56) = "Asendia"
        medication(57) = "Asendin"
        medication(58) = "Aspirin"
        medication(59) = "Aspirin Free Anacin"
        medication(60) = "Astemizole"
        medication(61) = "Atarax"
        medication(62) = "Atenolol"
        medication(63) = "Ativan"
        medication(64) = "Atretol"
        medication(65) = "Atropine sulfate"
        medication(66) = "Atrovent"
        medication(67) = "Augmentin"
        medication(68) = "Auralgan"
        medication(69) = "Auranofin"
        medication(70) = "Auroto Otic"
        medication(71) = "AVC"
        medication(72) = "Aventyl"
        medication(73) = "Axid"
        medication(74) = "Azithromycin"
        medication(75) = "Azmacort"
        medication(76) = "Azulfidine"
        medication(77) = "Bacticort"
        medication(78) = "Bactrim"
        medication(79) = "Bactroban"
        medication(80) = "Barbital"
        medication(81) = "Beazaedrine"
        medication(82) = "Beclomethasone"
        medication(83) = "Beclovent Inhalation Aerosol"
        medication(84) = "Beconase AQ Nasal Spray"
        medication(85) = "Beconase Inhalation Aerosol"
        medication(86) = "Beepen VK"
        medication(87) = "Bellatal"
        medication(88) = "Benadryl"
        medication(89) = "Benazepril hydrochloride"
        medication(90) = "Bentyl"
        medication(91) = "Benzac W"
        medication(92) = "Benzagel"
        medication(93) = "Benzamycin"
        medication(94) = "BenzaShave"
        medication(95) = "Benzonatate"
        medication(96) = "Benzoyl peroxide"
        medication(97) = "Benztropine mesylate"
        medication(98) = "Betagan"
        medication(99) = "Betamethasone dipropionate"
        medication(100) = "Betaxolol hydrochloride"
        medication(101) = "Betoptic"
        medication(102) = "Biaxin"
        medication(103) = "Biperiden"
        medication(104) = "Bleph-10"
        medication(105) = "Bonine"
        medication(106) = "Brethaire"
        medication(107) = "Brethine"
        medication(108) = "Brevicon"
        medication(109) = "Bricanyl"
        medication(110) = "Bromazepam"
        medication(111) = "Bromocriptine"
        medication(112) = "Bromocriptine mesylate"
        medication(113) = "Bromperidol"
        medication(114) = "Bromvalerylurea"
        medication(115) = "Brontex"
        medication(116) = "Budesonide"
        medication(117) = "Bumetanide"
        medication(118) = "Bumex"
        medication(119) = "Bupropion hydrochloride"
        medication(120) = "BuSpar"
        medication(121) = "Buspirone hydrochloride"
        medication(122) = "Butabarbital"
        medication(123) = "Butalbital"
        medication(124) = "Butaperazine"
        medication(125) = "Butisol"
        medication(126) = "Butoconazole nitrate"
        medication(127) = "Cafergot"
        medication(128) = "Caffeine"
        medication(129) = "Calan"
        medication(130) = "Calan SR"
        medication(131) = "Calcimar"
        medication(132) = "Calcitonin-salmon"
        medication(133) = "Calcitriol"
        medication(134) = "Calcium carbonate"
        medication(135) = "Caltrate 600"
        medication(136) = "Capoten"
        medication(137) = "Capozide"
        medication(138) = "Captopril"
        medication(139) = "Carafate"
        medication(140) = "Carbamazepine"
        medication(141) = "Cardene"
        medication(142) = "Cardizem"
        medication(143) = "Cardura"
        medication(144) = "Carisoprodol"
        medication(145) = "Carpipramine"
        medication(146) = "Cataflam"
        medication(147) = "Catapres"
        medication(148) = "Ceclor"
        medication(149) = "Cefaclor"
        medication(150) = "Cefadroxil monohydrate"
        medication(151) = "Cefixime"
        medication(152) = "Cefprozil"
        medication(153) = "Ceftin"
        medication(154) = "Cefuroxime axetil"
        medication(155) = "Cefzil"
        medication(156) = "Celontin"
        medication(157) = "Centrax"
        medication(158) = "Centrum"
        medication(159) = "Cephalexin hydrochloride"
        medication(160) = "Cephradine"
        medication(161) = "Chloral Hydrate"
        medication(162) = "Chlordiazepoxide"
        medication(163) = "Chlorhexidine gluconate"
        medication(164) = "Chlormezanone"
        medication(165) = "Chlorothiazide"
        medication(166) = "Chlorpheniramine maleate"
        medication(167) = "Chlorpheniramine tannate"
        medication(168) = "Chlorpramazine"
        medication(169) = "Chlorpromazine"
        medication(170) = "Chlorpropamide"
        medication(171) = "Chlorprothixene"
        medication(172) = "Chlorthalidone"
        medication(173) = "Chlorzoxazone"
        medication(174) = "Cholestyramine"
        medication(175) = "Choline magnesium trisalicylate"
        medication(176) = "Chronulac Syrup"
        medication(177) = "Cibalith-S (lithium citrate)"
        medication(178) = "Ciclopirox olamine"
        medication(179) = "Cimetidine"
        medication(180) = "Cipro"
        medication(181) = "Ciprofloxacin hydrochloride"
        medication(182) = "Cisapride"
        medication(183) = "Clarithromycin"
        medication(184) = "Claritin"
        medication(185) = "Claritin-D"
        medication(186) = "Clavulanate potassium"
        medication(187) = "Clemastine fumarate"
        medication(188) = "Cleocin T"
        medication(189) = "Cleocin Vaginal Cream"
        medication(190) = "Clindamycin phosphate"
        medication(191) = "Clindex"
        medication(192) = "Clinoril"
        medication(193) = "Clobetasol propionate"
        medication(194) = "Clocapramine"
        medication(195) = "Clofedanol"
        medication(196) = "Clomid"
        medication(197) = "Clomiphene Citrate"
        medication(198) = "Clomipramine"
        medication(199) = "Clomipramine hydrochloride"
        medication(200) = "Clonazepam"
        medication(201) = "Clonidine hydrochloride"
        medication(202) = "Clorazepate dipotassium"
        medication(203) = "Clotiazepam"
        medication(204) = "Clotrimazole"
        medication(205) = "Cloxazolam"
        medication(206) = "Clozapine"
        medication(207) = "Clozaril"
        medication(208) = "Co-Trimoxazole"
        medication(209) = "Coballth-S"
        medication(210) = "Codeine phosphate"
        medication(211) = "Cogentin"
        medication(212) = "Cognex"
        medication(213) = "Col-Probenecid"
        medication(214) = "Colace"
        medication(215) = "ColBenemid"
        medication(216) = "Colestid"
        medication(217) = "Colestipol hydrochloride"
        medication(218) = "Coly-Mycin S Otic"
        medication(219) = "Compazine"
        medication(220) = "Condylox"
        medication(221) = "Conjugated estrogens"
        medication(222) = "Contrax"
        medication(223) = "Corgard"
        medication(224) = "Corphenazine"
        medication(225) = "Cortisporin Ophthalmic Suspension"
        medication(226) = "Corzide"
        medication(227) = "Cotrim"
        medication(228) = "Coumadin"
        medication(229) = "Cromolyn sodium"
        medication(230) = "Cyclobenzaprine hydrochloride"
        medication(231) = "Cyclocort"
        medication(232) = "Cyclophosphamide"
        medication(233) = "Cyclosporine"
        medication(234) = "Cycrin"
        medication(235) = "Cylert"
        medication(236) = "Cyproheptadine hydrochloride"
        medication(237) = "Cytotec"
        medication(238) = "Cytoxan"
        medication(239) = "d-Pseudoephedrine hydrochloride"
        medication(240) = "Dalmane"
        medication(241) = "Darvocet-N"
        medication(242) = "Darvon"
        medication(243) = "Darvon Compound-65"
        medication(244) = "Darvon-N"
        medication(245) = "Daypro"
        medication(246) = "DDAVP"
        medication(247) = "Decadron Tablets"
        medication(248) = "Decadron Turbinaire and Respihaler"
        medication(249) = "Deconamine"
        medication(250) = "Deltasone"
        medication(251) = "Demerol"
        medication(252) = "Demulen"
        medication(253) = "Depakene"
        medication(254) = "Depakote"
        medication(255) = "Depo-Provera"
        medication(256) = "Dermacin"
        medication(257) = "Deserpidine"
        medication(258) = "Desipramine"
        medication(259) = "Desipramine hydrochloride"
        medication(260) = "Desirel"
        medication(261) = "Desmopressin acetate"
        medication(262) = "Desogen"
        medication(263) = "Desonide"
        medication(264) = "DesOwen"
        medication(265) = "Desoximetasone"
        medication(266) = "Desoxyn"
        medication(267) = "Desquam-E"
        medication(268) = "Desyrel"
        medication(269) = "Dexacort"
        medication(270) = "Dexamethasone"
        medication(271) = "Dexamethasone sodium phosphate"
        medication(272) = "Dexchlorpheniramine maleate"
        medication(273) = "Dexedrine"
        medication(274) = "Dextroamphetamine"
        medication(275) = "Dextroamphetamine sulfate"
        medication(276) = "DiaBeta"
        medication(277) = "Diabinese"
        medication(278) = "Diamox"
        medication(279) = "Diazepam"
        medication(280) = "Diclofenac Potassium"
        medication(281) = "Diclofenac sodium"
        medication(282) = "Dicloxacillin sodium"
        medication(283) = "Dicyclomine hydrochloride"
        medication(284) = "Diethylpropion hydrochloride"
        medication(285) = "Diethylstilbestrol (des)"
        medication(286) = "Diflorasone diacetate"
        medication(287) = "Diflucan"
        medication(288) = "Diflunisal"
        medication(289) = "Digoxin"
        medication(290) = "Dilantin"
        medication(291) = "Dilaudid"
        medication(292) = "Diltiazem hydrochloride"
        medication(293) = "Dimetane-DC"
        medication(294) = "Dipentum"
        medication(295) = "Diphenhydramine hydrochloride"
        medication(296) = "Dipivefrin hydrochloride"
        medication(297) = "Diprolene"
        medication(298) = "Dipropionate"
        medication(299) = "Dipyridamole"
        medication(300) = "Disalcid"
        medication(301) = "Disopyramide phosphate"
        medication(302) = "Ditropan"
        medication(303) = "Diuril"
        medication(304) = "Divalproex sodium"
        medication(305) = "Docusate sodium"
        medication(306) = "Dolobid"
        medication(307) = "Donnatal"
        medication(308) = "Doral"
        medication(309) = "Doryx"
        medication(310) = "Doxazosin mesylate"
        medication(311) = "Doxepin"
        medication(312) = "Doxepin hydrochloride"
        medication(313) = "Doxycycline hyclate"
        medication(314) = "Duphalac"
        medication(315) = "Duricef"
        medication(316) = "Dyazide"
        medication(317) = "Dynacin"
        medication(318) = "DynaCirc"
        medication(319) = "E-Mycin"
        medication(320) = "E.E.S."
        medication(321) = "Echothiophate iodide"
        medication(322) = "Econazole nitrate"
        medication(323) = "Ecotrin"
        medication(324) = "Effer-Syllium"
        medication(325) = "Effexor"
        medication(326) = "Efudex"
        medication(327) = "Eitonyl"
        medication(328) = "Elavil"
        medication(329) = "Eldepryl"
        medication(330) = "Elocon"
        medication(331) = "Empirin"
        medication(332) = "Empirin with Codeine"
        medication(333) = "Enalapril maleate"
        medication(334) = "Endep"
        medication(335) = "Enoxacin"
        medication(336) = "Entex LA"
        medication(337) = "Epitol"
        medication(338) = "Equanil"
        medication(339) = "Ergoloid mesylates"
        medication(340) = "Ergotamine tartrate"
        medication(341) = "Ery-Tab"
        medication(342) = "ERYC"
        medication(343) = "Erycette"
        medication(344) = "Erythrocin"
        medication(345) = "Erythromycin ethylsuccinate"
        medication(346) = "Erythromycin, Oral"
        medication(347) = "Erythromycin, Topical"
        medication(348) = "Esgic"
        medication(349) = "Esgic Plus"
        medication(350) = "Esidrix"
        medication(351) = "Eskalith"
        medication(352) = "Eskallth"
        medication(353) = "Estazolam"
        medication(354) = "Estrace"
        medication(355) = "Estraderm"
        medication(356) = "Estradiol"
        medication(357) = "Estropipate"
        medication(358) = "Ethenzamide"
        medication(359) = "Etizolam"
        medication(360) = "Etodolac"
        medication(361) = "Eulexin"
        medication(362) = "Exgest LA"
        medication(363) = "Famciclovir"
        medication(364) = "Famotidine"
        medication(365) = "Famvir"
        medication(366) = "Fastin"
        medication(367) = "Felbamate"
        medication(368) = "Felbatol"
        medication(369) = "Feldene"
        medication(370) = "Felodipine"
        medication(371) = "Femstat"
        medication(372) = "Fenfluramine hydrochloride"
        medication(373) = "Fenoprofen calcium"
        medication(374) = "Fiberall Natural"
        medication(375) = "Finasteride"
        medication(376) = "Fioricet"
        medication(377) = "Fiorinal"
        medication(378) = "Fiorinal with Codeine"
        medication(379) = "Flagyl"
        medication(380) = "Flavoxate hydrochloride"
        medication(381) = "Flecainide acetate"
        medication(382) = "Flexeril"
        medication(383) = "Floxin"
        medication(384) = "Fluconazole"
        medication(385) = "Fludiazepam"
        medication(386) = "Flunisolide"
        medication(387) = "Flunitrazepam"
        medication(388) = "Fluocinonide"
        medication(389) = "Fluorometholone"
        medication(390) = "Fluorouracil"
        medication(391) = "Fluoxetine hydrochloride"
        medication(392) = "Fluoxymesterone"
        medication(393) = "Fluphenazine"
        medication(394) = "Flurazepam"
        medication(395) = "Flurazepam hydrochloride"
        medication(396) = "Flurbiprofen"
        medication(397) = "Flutamide"
        medication(398) = "Fluvastatin sodium"
        medication(399) = "Fluvoxamine maleate"
        medication(400) = "FML"
        medication(401) = "Fosinopril sodium"
        medication(402) = "Fulvicin P/G"
        medication(403) = "Furosemide"
        medication(404) = "Gabapentin"
        medication(405) = "Gantrisin"
        medication(406) = "Garamycin Ophthalmic"
        medication(407) = "Gaviscon"
        medication(408) = "Gelusil"
        medication(409) = "Gemcor"
        medication(410) = "Gemfibrozil"
        medication(411) = "Gemonil"
        medication(412) = "Genora"
        medication(413) = "Gentamicin sulfate"
        medication(414) = "Genuine Bayer"
        medication(415) = "Glipizide"
        medication(416) = "Glucotrol"
        medication(417) = "Glutethimide"
        medication(418) = "Glyburide"
        medication(419) = "Glynase"
        medication(420) = "Gris-PEG"
        medication(421) = "Grisactin"
        medication(422) = "Griseofulvin"
        medication(423) = "Guaifenesin"
        medication(424) = "Guanabenz acetate"
        medication(425) = "Guanfacine hydrochloride"
        medication(426) = "Gyne-Lotrimin"
        medication(427) = "Habitrol"
        medication(428) = "Halazepam"
        medication(429) = "Halcion"
        medication(430) = "Haldol"
        medication(431) = "Halfprin"
        medication(432) = "Haloperidol"
        medication(433) = "Halotestin"
        medication(434) = "Haloxazolam"
        medication(435) = "Harmonyl"
        medication(436) = "Hismanal"
        medication(437) = "Human chorionic gonadotropin"
        medication(438) = "Humegon"
        medication(439) = "Humulin"
        medication(440) = "Humulin 70/30"
        medication(441) = "Humulin BR &amp; R"
        medication(442) = "Humulin L &amp; U"
        medication(443) = "Humulin N"
        medication(444) = "Hydergine"
        medication(445) = "Hydrochlorothiazide"
        medication(446) = "Hydrocil Instant"
        medication(447) = "Hydrocodone bitartrate"
        medication(448) = "Hydrocortisone"
        medication(449) = "HydroDIURIL"
        medication(450) = "Hydromorphone hydrochloride"
        medication(451) = "Hydroxychloroquine sulfate"
        medication(452) = "Hydroxyzine"
        medication(453) = "Hydroxyzine hydrochloride"
        medication(454) = "Hygroton"
        medication(455) = "Hyoscyamine sulfate"
        medication(456) = "Hytone"
        medication(457) = "Hytrin"
        medication(458) = "Ibuprofen"
        medication(459) = "Iletin I"
        medication(460) = "Iletin I Regular"
        medication(461) = "Iletin I, Lente"
        medication(462) = "Iletin I, Semilente"
        medication(463) = "Iletin II, Beef"
        medication(464) = "Iletin II, Pork"
        medication(465) = "Ilosone"
        medication(466) = "Imdur"
        medication(467) = "Imipramine"
        medication(468) = "Imipramine hydrochloride"
        medication(469) = "Imitrex Injection"
        medication(470) = "Imodium"
        medication(471) = "Indapamide"
        medication(472) = "Inderal"
        medication(473) = "Inderide"
        medication(474) = "Indocin"
        medication(475) = "Indomethacin"
        medication(476) = "Indomethacine"
        medication(477) = "Insulatard NPH"
        medication(478) = "Insulatard NPH Human"
        medication(479) = "Insulin"
        medication(480) = "Intal"
        medication(481) = "Ionamin, Oby-Cap"
        medication(482) = "Ipratropium bromide"
        medication(483) = "Ismo"
        medication(484) = "Isocaboxazid"
        medication(485) = "Isollyl Improved"
        medication(486) = "Isoniazid"
        medication(487) = "Isoptin"
        medication(488) = "Isoptin SR"
        medication(489) = "Isopto Carpine"
        medication(490) = "Isordil"
        medication(491) = "Isosorbide dinitrate"
        medication(492) = "Isosorbide mononitrate"
        medication(493) = "Isotretinoin"
        medication(494) = "Isradipine"
        medication(495) = "Itraconazole"
        medication(496) = "K-DUR"
        medication(497) = "KAON-CL"
        medication(498) = "Keflex"
        medication(499) = "Keftab"
        medication(500) = "Ketoconazole"
        medication(501) = "Ketoprofen"
        medication(502) = "Ketorolac tromethamine"
        medication(503) = "Klonopin"
        medication(504) = "Klor-Con"
        medication(505) = "Konsyl"
        medication(506) = "Kwell"
        medication(507) = "Labetalol hydrochloride"
        medication(508) = "Lactulose"
        medication(509) = "Lamictal"
        medication(510) = "Lamotrigine"
        medication(511) = "Lanoxin"
        medication(512) = "Lasix"
        medication(513) = "Lente Insulin"
        medication(514) = "Lescol"
        medication(515) = "Leuprolide acetate"
        medication(516) = "Levlen"
        medication(517) = "Levobunolol hydrochloride"
        medication(518) = "Levomepromazine"
        medication(519) = "Levonorgestrel implants"
        medication(520) = "Levothroid"
        medication(521) = "Levothyroxine"
        medication(522) = "Levoxyl"
        medication(523) = "Levsin"
        medication(524) = "Librax"
        medication(525) = "Libritabs"
        medication(526) = "Librium"
        medication(527) = "Lidex"
        medication(528) = "Limbitrol"
        medication(529) = "Lindane"
        medication(530) = "Lisinopril"
        medication(531) = "Lithane"
        medication(532) = "Lithium"
        medication(533) = "Lithium carbonate"
        medication(534) = "Lithobid"
        medication(535) = "Lithonate"
        medication(536) = "Lithotabs"
        medication(537) = "Lo/Ovral"
        medication(538) = "Lodine"
        medication(539) = "Loestrin"
        medication(540) = "Lomefloxacin hydrochloride"
        medication(541) = "Lomotil"
        medication(542) = "Loperamide hydrochloride"
        medication(543) = "Lopid"
        medication(544) = "Lopressor"
        medication(545) = "Loprox"
        medication(546) = "Lopurin"
        medication(547) = "Lorabid"
        medication(548) = "Loracarbef"
        medication(549) = "Loratadine"
        medication(550) = "Lorazepam"
        medication(551) = "Lorelco"
        medication(552) = "Lortab"
        medication(553) = "Lotensin"
        medication(554) = "Lotrimin"
        medication(555) = "Lotrisone"
        medication(556) = "Lovastatin"
        medication(557) = "Loxapine"
        medication(558) = "Loxitane"
        medication(559) = "Lozol"
        medication(560) = "Ludiomil"
        medication(561) = "Luminal"
        medication(562) = "Lupron Depot (3.75 mg)"
        medication(563) = "Luride"
        medication(564) = "Luvox"
        medication(565) = "Maalox"
        medication(566) = "Maalox Daily Fiber Therapy"
        medication(567) = "Macrobid"
        medication(568) = "Macrodantin"
        medication(569) = "Maprotiline"
        medication(570) = "Maprotiline hydrochloride"
        medication(571) = "Maprotyline"
        medication(572) = "Marplan"
        medication(573) = "Materna"
        medication(574) = "Maxaquin"
        medication(575) = "Maxzide"
        medication(576) = "Mebaral"
        medication(577) = "Meclizine hydrochloride"
        medication(578) = "Meclofenamate sodium"
        medication(579) = "Meclomen"
        medication(580) = "Medazepam"
        medication(581) = "Medrol"
        medication(582) = "Medroxyprogesterone acetate"
        medication(583) = "Mefenamic acid"
        medication(584) = "Megace"
        medication(585) = "Megestrol acetate"
        medication(586) = "Mellaril"
        medication(587) = "Menotropins"
        medication(588) = "Meperidine hydrochloride"
        medication(589) = "Mephobarbital"
        medication(590) = "Meprobamate"
        medication(591) = "Meprospan"
        medication(592) = "Mesalamine"
        medication(593) = "Mesantoin"
        medication(594) = "Mesoridazine"
        medication(595) = "Metamucil"
        medication(596) = "Metaprel"
        medication(597) = "Metaproterenol sulfate"
        medication(598) = "Methamphetamine"
        medication(599) = "Metharbital"
        medication(600) = "Methazolamide"
        medication(601) = "Methergine"
        medication(602) = "Methocarbamol"
        medication(603) = "Methotrexate"
        medication(604) = "Methyldopa"
        medication(605) = "Methylergonovine maleate"
        medication(606) = "Methylphenidate hydrochloride"
        medication(607) = "Methylprednisolone"
        medication(608) = "Methyltestosterone"
        medication(609) = "Methysergide maleate"
        medication(610) = "Metoclopramide hydrochloride"
        medication(611) = "Metolazone"
        medication(612) = "Metoprolol tartrate"
        medication(613) = "Metrodin"
        medication(614) = "Metrogel-Vaginal"
        medication(615) = "Metronidazole"
        medication(616) = "Metrotabs"
        medication(617) = "Mevacor"
        medication(618) = "Mexiletine hydrochloride"
        medication(619) = "Mexitil"
        medication(620) = "Mianserin"
        medication(621) = "Miconazole nitrate"
        medication(622) = "Micro-K"
        medication(623) = "Micronase"
        medication(624) = "Micronor"
        medication(625) = "Midol"
        medication(626) = "Midrin"
        medication(627) = "Milontin"
        medication(628) = "Miltovn"
        medication(629) = "Miltown"
        medication(630) = "Minipress"
        medication(631) = "Minocin"
        medication(632) = "Minocycline hydrochloride"
        medication(633) = "Minoxidil"
        medication(634) = "Misoprostol"
        medication(635) = "Mixtard 70/30"
        medication(636) = "Mixtard Human 70/30"
        medication(637) = "Moban"
        medication(638) = "Modicon"
        medication(639) = "Moduretic"
        medication(640) = "Molindone"
        medication(641) = "Mometasone furoate"
        medication(642) = "Monistat"
        medication(643) = "Monoket"
        medication(644) = "Monopril"
        medication(645) = "Morhylphenidate"
        medication(646) = "Morphine sulfate"
        medication(647) = "Motrin"
        medication(648) = "MS Contin"
        medication(649) = "Multivitamins"
        medication(650) = "Mupirocin"
        medication(651) = "Mycelex"
        medication(652) = "Mycelex-7"
        medication(653) = "Myco-Triacet II"
        medication(654) = "Mycolog-II"
        medication(655) = "Mykrox"
        medication(656) = "Mylanta"
        medication(657) = "Mysoline"
        medication(658) = "Mytrex"
        medication(659) = "Nabumetone"
        medication(660) = "Nadolol"
        medication(661) = "Nafarelin acetate"
        medication(662) = "Nalfon"
        medication(663) = "Naltrexone hydrochloride"
        medication(664) = "Naphcon-A"
        medication(665) = "Naprosyn"
        medication(666) = "Naproxen"
        medication(667) = "Naproxen sodium"
        medication(668) = "Nardil"
        medication(669) = "Nasacort"
        medication(670) = "Nasalcrom"
        medication(671) = "Nasalide"
        medication(672) = "Natalins Rx"
        medication(673) = "Natural thyroid hormones TC and TD"
        medication(674) = "Navane"
        medication(675) = "Nedocromil sodium"
        medication(676) = "Nefazodone hydrochloride"
        medication(677) = "Nembutal"
        medication(678) = "Neodecadron Ophthalmic"
        medication(679) = "Neomycin sulfate"
        medication(680) = "Neptazane"
        medication(681) = "Neurontin"
        medication(682) = "Niacin"
        medication(683) = "Nicardipine hydrochloride"
        medication(684) = "Nicobid"
        medication(685) = "Nicoderm"
        medication(686) = "Nicolar"
        medication(687) = "Nicorette"
        medication(688) = "Nicotine polacrilex"
        medication(689) = "Nicotrol"
        medication(690) = "Nifedipine"
        medication(691) = "Nimetazepam"
        medication(692) = "Nitrazepam"
        medication(693) = "Nitro-Bid"
        medication(694) = "Nitro-Dur"
        medication(695) = "Nitrofurantoin"
        medication(696) = "Nitroglycerin"
        medication(697) = "Nitrolingual Spray"
        medication(698) = "Nitrostat Tablets"
        medication(699) = "Nizatidine"
        medication(700) = "Nizoral"
        medication(701) = "Noctec"
        medication(702) = "Nolamine"
        medication(703) = "Nolvadex"
        medication(704) = "Nordette"
        medication(705) = "Norethin"
        medication(706) = "Norfloxacin"
        medication(707) = "Norgesic"
        medication(708) = "Norgesic Forte"
        medication(709) = "Norinyl"
        medication(710) = "Normodyne"
        medication(711) = "Noroxin"
        medication(712) = "Norpace"
        medication(713) = "Norplant"
        medication(714) = "Norpramin"
        medication(715) = "Nortriptyline"
        medication(716) = "Nortriptyline hydrochloride"
        medication(717) = "Norvasc"
        medication(718) = "Novolin 70/30"
        medication(719) = "Novolin L"
        medication(720) = "Novolin N"
        medication(721) = "Novolin R"
        medication(722) = "NPH Iletin I"
        medication(723) = "NPH Iletin II, Beef"
        medication(724) = "NPH Iletin II, Pork"
        medication(725) = "NPH Insulin"
        medication(726) = "Ofloxacin"
        medication(727) = "Ogen"
        medication(728) = "Olsalazine sodium"
        medication(729) = "Omeprazole"
        medication(730) = "Omnipen"
        medication(731) = "Ondansetron hydrochloride"
        medication(732) = "Oral Contraceptives"
        medication(733) = "Orasone"
        medication(734) = "Oreton Methyl"
        medication(735) = "Orinase"
        medication(736) = "Ortho Tri-Cyclen"
        medication(737) = "Ortho-Cept"
        medication(738) = "Ortho-Cyclen"
        medication(739) = "Ortho-Est"
        medication(740) = "Ortho-Novum"
        medication(741) = "Orudis"
        medication(742) = "Oruvail"
        medication(743) = "Os-Cal 500"
        medication(744) = "Ovcon"
        medication(745) = "Ovral"
        medication(746) = "Oxaprozin"
        medication(747) = "Oxazepam"
        medication(748) = "Oxiconazole nitrate"
        medication(749) = "Oxistat"
        medication(750) = "Oxybutynin chloride"
        medication(751) = "Oxycodone hydrochloride"
        medication(752) = "Oystercal 500"
        medication(753) = "Paclitaxel"
        medication(754) = "Pamelor"
        medication(755) = "Panadol"
        medication(756) = "Pancrease"
        medication(757) = "Pancrease MT"
        medication(758) = "Pancrelipase"
        medication(759) = "Parafon Forte DSC"
        medication(760) = "Pargyline"
        medication(761) = "Parlodel"
        medication(762) = "Parmitil"
        medication(763) = "Parnate"
        medication(764) = "Paroxetine hydrochloride"
        medication(765) = "Pathocil"
        medication(766) = "Paxil"
        medication(767) = "Paxipam"
        medication(768) = "PBZ-SR"
        medication(769) = "PCE"
        medication(770) = "Pediapred"
        medication(771) = "Pediazole"
        medication(772) = "Peganone"
        medication(773) = "Pemoline"
        medication(774) = "Pen-Vee K"
        medication(775) = "Penetrex"
        medication(776) = "Penicillin V Potassium"
        medication(777) = "Pentasa"
        medication(778) = "Pentobarbital"
        medication(779) = "Pentotal"
        medication(780) = "Pentoxifylline"
        medication(781) = "Pepcid"
        medication(782) = "Percocet"
        medication(783) = "Perdiem Fiber"
        medication(784) = "Pergonal"
        medication(785) = "Periactin"
        medication(786) = "Peridex"
        medication(787) = "Perphenazine"
        medication(788) = "Persantine"
        medication(789) = "Pertoframe"
        medication(790) = "Phenacetin"
        medication(791) = "Phenaphen with Codeine"
        medication(792) = "Phenazopyridine hydrochloride"
        medication(793) = "Phenelzine"
        medication(794) = "Phenelzine sulfate"
        medication(795) = "Phenergan"
        medication(796) = "Phenergan with Codeine"
        medication(797) = "Phenobarbital"
        medication(798) = "Phentermine hydrochloride"
        medication(799) = "Phenylephrine tannate"
        medication(800) = "Phenylpropanolamine"
        medication(801) = "Phenytoin"
        medication(802) = "Phenytoin sodium"
        medication(803) = "Phospholine Iodide"
        medication(804) = "Pilocar"
        medication(805) = "Pilocarpine hydrochloride"
        medication(806) = "Pilopine HS Gel"
        medication(807) = "Pindolol"
        medication(808) = "Piroxicam"
        medication(809) = "Plaquenil"
        medication(810) = "Plendil"
        medication(811) = "Podofilox"
        medication(812) = "Polaramine"
        medication(813) = "Poly-Vi-Flor"
        medication(814) = "Polycillin"
        medication(815) = "Polymyxin B sulfate"
        medication(816) = "Pondimin"
        medication(817) = "Ponstel"
        medication(818) = "Potassium chloride"
        medication(819) = "Pravachol"
        medication(820) = "Pravastatin sodium"
        medication(821) = "Prazepam"
        medication(822) = "Prazosin hydrochloride"
        medication(823) = "Pred Forte"
        medication(824) = "Prednisolone acetate"
        medication(825) = "Prednisone"
        medication(826) = "Premarin"
        medication(827) = "Premphase"
        medication(828) = "Prempro"
        medication(829) = "Prilosec"
        medication(830) = "Primidone"
        medication(831) = "Principen"
        medication(832) = "Prinivil"
        medication(833) = "Prinzide"
        medication(834) = "Probucol"
        medication(835) = "Procainamide hydrochloride"
        medication(836) = "Procan SR"
        medication(837) = "Procardia"
        medication(838) = "Procardia XL"
        medication(839) = "Prochlorperazine"
        medication(840) = "proctoCream-HC"
        medication(841) = "Profasi"
        medication(842) = "Prolixin"
        medication(843) = "Promazine"
        medication(844) = "Promethazine"
        medication(845) = "Promethazine hydrochloride"
        medication(846) = "Pronestyl-SR"
        medication(847) = "Propafenone"
        medication(848) = "Propanolol"
        medication(849) = "Propericyazine"
        medication(850) = "Propine"
        medication(851) = "propoxyphene hydrochloride"
        medication(852) = "propoxyphene napsylate"
        medication(853) = "Propranolol hydrochloride"
        medication(854) = "Propulsid"
        medication(855) = "Proscar"
        medication(856) = "ProSom"
        medication(857) = "ProStep"
        medication(858) = "Protamine, Zinc"
        medication(859) = "Protostat"
        medication(860) = "Protriptyline"
        medication(861) = "Proventil"
        medication(862) = "Provera"
        medication(863) = "Prozac"
        medication(864) = "Pseudoephedrine hydrochloride"
        medication(865) = "Pseudoephedrine sulfate"
        medication(866) = "Psorcon"
        medication(867) = "Psyllium"
        medication(868) = "Pyrazinamide"
        medication(869) = "Pyridium"
        medication(870) = "Pyrilamine tannate"
        medication(871) = "Quazepam"
        medication(872) = "Questran"
        medication(873) = "Questran Light"
        medication(874) = "Quibron T/SR"
        medication(875) = "Quide"
        medication(876) = "Quinapril hydrochloride"
        medication(877) = "Quinidex Extentabs"
        medication(878) = "Quinidine sulfate"
        medication(879) = "Ramipril"
        medication(880) = "Ranitidine hydrochloride"
        medication(881) = "Reglan"
        medication(882) = "Regular Insulin"
        medication(883) = "Reguloid"
        medication(884) = "Relafen"
        medication(885) = "Repolse"
        medication(886) = "Restoril"
        medication(887) = "Retin-A"
        medication(888) = "Retrovir"
        medication(889) = "Revia"
        medication(890) = "Rheumatrex"
        medication(891) = "Rhinocort"
        medication(892) = "Ridaura"
        medication(893) = "Rifampin"
        medication(894) = "Rifater"
        medication(895) = "Risperdal"
        medication(896) = "Risperidone"
        medication(897) = "Ritalin"
        medication(898) = "Robaxin"
        medication(899) = "Rocaltrol"
        medication(900) = "Rogaine"
        medication(901) = "Rolaids"
        medication(902) = "Rondec"
        medication(903) = "Rowasa"
        medication(904) = "Roxicet"
        medication(905) = "Ru-Tuss Tablets"
        medication(906) = "Rufen"
        medication(907) = "Rynatan"
        medication(908) = "Rythmol"
        medication(909) = "Salsalate"
        medication(910) = "Sandimmune"
        medication(911) = "Sansert"
        medication(912) = "Scopolamine hydrobromide"
        medication(913) = "Secobarbital"
        medication(914) = "Seconal"
        medication(915) = "Sectral"
        medication(916) = "Seldane"
        medication(917) = "Selegiline hydrochloride"
        medication(918) = "Semprex-D"
        medication(919) = "Septra"
        medication(920) = "Ser-Ap-Es"
        medication(921) = "Serax"
        medication(922) = "Sereatil"
        medication(923) = "Serophene"
        medication(924) = "Sertraline"
        medication(925) = "Serutan"
        medication(926) = "Serzone"
        medication(927) = "Silvadene Cream 1%"
        medication(928) = "Silver sulfadiazine"
        medication(929) = "Simvastatin"
        medication(930) = "Sinemet CR"
        medication(931) = "Sinequan"
        medication(932) = "Slow-K"
        medication(933) = "Sodium fluoride"
        medication(934) = "Sodium Sulamyd"
        medication(935) = "Soma"
        medication(936) = "Sorbitrate"
        medication(937) = "Sparine"
        medication(938) = "Spectazole Cream"
        medication(939) = "Spironolactone"
        medication(940) = "Spirozide"
        medication(941) = "Sporanox"
        medication(942) = "Stavudine"
        medication(943) = "Stelazine"
        medication(944) = "Stimate"
        medication(945) = "Stuartnatal Plus"
        medication(946) = "Sucralfate"
        medication(947) = "Sulfacetamide sodium"
        medication(948) = "Sulfamethoxazole"
        medication(949) = "Sulfanilamide"
        medication(950) = "Sulfasalazine"
        medication(951) = "Sulfisoxazole"
        medication(952) = "Sulfisoxazole acetyl"
        medication(953) = "Sulindac"
        medication(954) = "Sulpiride"
        medication(955) = "Sultrin"
        medication(956) = "Sumatriptan succinate"
        medication(957) = "Sumycin"
        medication(958) = "Suprax"
        medication(959) = "Surmoatil"
        medication(960) = "Surmontil"
        medication(961) = "Syllact"
        medication(962) = "Synalgos-DC"
        medication(963) = "Synarel"
        medication(964) = "Synthroid"
        medication(965) = "T-Phyl"
        medication(966) = "T-Stat"
        medication(967) = "Tacrine hydrochloride"
        medication(968) = "Tagamet"
        medication(969) = "Talwin Compound"
        medication(970) = "Tambocor"
        medication(971) = "Tamoxifen citrate"
        medication(972) = "Taractan"
        medication(973) = "Tavist"
        medication(974) = "Taxol"
        medication(975) = "Tegretol"
        medication(976) = "Temazepam"
        medication(977) = "Temovate"
        medication(978) = "Ten-K"
        medication(979) = "Tenex"
        medication(980) = "Tenoretic"
        medication(981) = "Tenormin"
        medication(982) = "Tenuate"
        medication(983) = "Terazol 3"
        medication(984) = "Terazosin hydrochloride I"
        medication(985) = "Terbutaline sulfate"
        medication(986) = "Terconazole"
        medication(987) = "Terfenadine"
        medication(988) = "Tessalon"
        medication(989) = "Testred"
        medication(990) = "Tetracycline hydrochloride"
        medication(991) = "Thalitone"
        medication(992) = "Theo-Dur"
        medication(993) = "Theochron"
        medication(994) = "Theophylline"
        medication(995) = "Theragran"
        medication(996) = "Theroxide"
        medication(997) = "Thioridazine hydrochloride"
        medication(998) = "Thiothixene"
        medication(999) = "Thloridazine"
        medication(1000) = "Thorazine"
        medication(1001) = "Tigan"
        medication(1002) = "Tilade"
        medication(1003) = "Timiperone"
        medication(1004) = "Timolol maleate"
        medication(1005) = "Timoptic"
        medication(1006) = "Tindal"
        medication(1007) = "Tioconazole"
        medication(1008) = "Tobramycin"
        medication(1009) = "Tobrex"
        medication(1010) = "Tocainide hydrochloride"
        medication(1011) = "Tofranil"
        medication(1012) = "Tolazamide"
        medication(1013) = "Tolbutamide"
        medication(1014) = "Tolectin"
        medication(1015) = "Tolinase"
        medication(1016) = "Tolmetin sodium"
        medication(1017) = "Tonocard"
        medication(1018) = "Topicort"
        medication(1019) = "Toradol"
        medication(1020) = "Totacillin"
        medication(1021) = "Trandate"
        medication(1022) = "Transderm-Nitro"
        medication(1023) = "Tranxene"
        medication(1024) = "Tranxene-SD"
        medication(1025) = "Tranxene-SD Half Strength"
        medication(1026) = "Tranylcypromine"
        medication(1027) = "Trazodone"
        medication(1028) = "Trazodone hydrochloride"
        medication(1029) = "Trental"
        medication(1030) = "Tretinoin"
        medication(1031) = "Triamcinolone acetonide"
        medication(1032) = "Triamterene"
        medication(1033) = "Triavil"
        medication(1034) = "Triazolam"
        medication(1035) = "Tridesilon"
        medication(1036) = "Trifluoperazine"
        medication(1037) = "Trifluoperazine hydrochloride"
        medication(1038) = "Triflupromazine"
        medication(1039) = "Trihexyphenidyl"
        medication(1040) = "Trihexyphenidyl hydrochloride"
        medication(1041) = "Trilafon"
        medication(1042) = "Trilisate"
        medication(1043) = "Trimethadione"
        medication(1044) = "Trimethobenzamide hydrochloride"
        medication(1045) = "Trimethoprim"
        medication(1046) = "Trimipramine"
        medication(1047) = "Trimipramine maleate"
        medication(1048) = "Trimox"
        medication(1049) = "Trinalin Repetabs"
        medication(1050) = "Tripelennamine hydrochloride"
        medication(1051) = "Triphasil"
        medication(1052) = "Triple Sulfa"
        medication(1053) = "Tums"
        medication(1054) = "Tussi-Organidin NR"
        medication(1055) = "Tussionex"
        medication(1056) = "Tylenol"
        medication(1057) = "Tylenol with Codeine"
        medication(1058) = "Tylox"
        medication(1059) = "Ultracef"
        medication(1060) = "Ultralente Insulin"
        medication(1061) = "Ultrase"
        medication(1062) = "Urised"
        medication(1063) = "Urispas"
        medication(1064) = "Urofollitropin"
        medication(1065) = "Ursodiol"
        medication(1066) = "V-cillin K"
        medication(1067) = "Vagistat-1"
        medication(1068) = "Valium"
        medication(1069) = "Valproic acid"
        medication(1070) = "Vancenase AQ Nasal Spray"
        medication(1071) = "Vancenase Nasal Inhaler"
        medication(1072) = "Vanceril Inhaler"
        medication(1073) = "Vaseretic"
        medication(1074) = "Vasotec"
        medication(1075) = "Veetids"
        medication(1076) = "Velosef"
        medication(1077) = "Velosulin"
        medication(1078) = "Velosulin Human"
        medication(1079) = "Venlafaxine hydrochloride"
        medication(1080) = "Ventolin"
        medication(1081) = "Verapamil hydrochloride"
        medication(1082) = "Verelan"
        medication(1083) = "Vespria"
        medication(1084) = "Vi-Daylin"
        medication(1085) = "Vibra-Tabs"
        medication(1086) = "Vibramycin"
        medication(1087) = "Vicodin"
        medication(1088) = "Viokase"
        medication(1089) = "Visken"
        medication(1090) = "Vistaril"
        medication(1091) = "Vivactil"
        medication(1092) = "Volmax Extended Release Tablets"
        medication(1093) = "Voltaren"
        medication(1094) = "Warfarin sodium"
        medication(1095) = "Wellbutrin"
        medication(1096) = "Wymox"
        medication(1097) = "Wytensin"
        medication(1098) = "Xanax"
        medication(1099) = "Zantac"
        medication(1100) = "Zarontin"
        medication(1101) = "Zaroxolyn"
        medication(1102) = "Zerit"
        medication(1103) = "Zestoretic"
        medication(1104) = "Zestril"
        medication(1105) = "Zidovudine"
        medication(1106) = "Zithromax"
        medication(1107) = "Zocor"
        medication(1108) = "Zofran"
        medication(1109) = "Zoloft"
        medication(1110) = "Zolpidem tartrate"
        medication(1111) = "Zotepine"
        medication(1112) = "Zovirax"
        medication(1113) = "Zydone"
        medication(1114) = "Zyloprim"

    End Sub
    Public Sub RebuildAllClient()
        Dim oConnection As New OdbcConnection(strconn)
        Dim tq As String
        getconn()
        If userallrig Then
            If listoldcli Then
                tq = "select rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull, client_key from clients order by lname, fname, mname"
            Else
                tq = "select rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull, client_key from clients where is_current=1 order by lname, fname, mname"
            End If
        Else
            If listoldcli Then
                tq = "select rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull, clients.client_key from clients,grants where grants.client_key=" & userstafky.ToString.Trim & " and grants.client_key=clients.client_key order by clients.lname, clients.fname, clients.mname"
            Else
                tq = "select rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull, clients.client_key from clients,grants where grants.client_key=" & userstafky.ToString.Trim & " and grants.client_key=clients.client_key and clients.is_current=1 order by clients.lname, clients.fname, clients.mname"
            End If
        End If
        Dim daClients As New OdbcDataAdapter
        Dim dsClients As New DataSet
        Try
            oCmd.CommandText = tq
            daClients.SelectCommand = oCmd
            daClients.Fill(dsClients, "Clients")
        Catch ex As Exception
            MsgBox("Error: Unable to access Clients table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Client Goals")
        End Try
        If dsClients.Tables("Clients").Rows.Count > 0 Then
            Dim RowClients As DataRow
            Dim z As Integer
            ReDim allClient(dsClients.Tables("Clients").Rows.Count - 1)
            z = 0
            For Each RowClients In dsClients.Tables("Clients").Rows
                allClient(z).clifull = RowClients("clifull").ToString.Trim
                allClient(z).clikey = RowClients("client_key")
                z = z + 1
            Next
        Else
            ReDim allClient(0)
            allClient(0).clifull = ""
            allClient(0).clikey = 0
        End If
        dropconn(oConnection)
    End Sub
    Public Sub RebuildPicklists()
        Dim oConnection As New OdbcConnection(strconn)
        Dim tq As String
        Dim Kounter As Integer
        getconn()
        If permitted("PIKLIST", "SELECT") Then

            ' Load States array
            Dim daStates As New OdbcDataAdapter
            Dim dsStates As New DataSet
            tq = "select code from piklist where fieldd='State'"
            Try
                oCmd.CommandText = tq
                daStates.SelectCommand = oCmd
                daStates.Fill(dsStates, "States")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select State Codes")
            End Try
            Kounter = 1
            If dsStates.Tables("States").Rows.Count > 0 Then
                Dim RowStates As DataRow
                ReDim allState(dsStates.Tables("States").Rows.Count - 1)
                Kounter = 0
                For Each RowStates In dsStates.Tables("States").Rows
                    allState(Kounter) = RowStates("code").ToString.Trim
                    Kounter = Kounter + 1
                Next
            Else
                ReDim allState(0)
                allState(0) = ""
            End If
            dsStates.Dispose()
            daStates.Dispose()

            'Load Medication Array
            Dim daMeds As New OdbcDataAdapter
            Dim dsMeds As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'MEDS.MEDICINE'"
            Try
                oCmd.CommandText = tq
                daMeds.SelectCommand = oCmd
                daMeds.Fill(dsMeds, "Meds")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Med Codes")
            End Try
            If dsMeds.Tables("Meds").Rows.Count > 0 Then
                Dim RowMeds As DataRow
                'ReDim medication(1114 + (dsMeds.Tables("Meds").Rows.Count - 1))
                'medFill()
                'Kounter = 1115
                ReDim medication(dsMeds.Tables("Meds").Rows.Count - 1)
                Kounter = 0
                For Each RowMeds In dsMeds.Tables("Meds").Rows
                    If "" <> RowMeds("item").ToString.Trim Then
                        medication(Kounter) = RowMeds("item").ToString.Trim
                        Kounter = Kounter + 1
                    End If
                Next
            Else
                medFill()
            End If
            dsMeds.Dispose()
            daMeds.Dispose()

            ' Load County Array
            Dim daCounty As New OdbcDataAdapter
            Dim dsCounty As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.COUNTY'"
            Try
                oCmd.CommandText = tq
                daCounty.SelectCommand = oCmd
                daCounty.Fill(dsCounty, "County")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select County Codes")
            End Try
            If dsCounty.Tables("County").Rows.Count > 0 Then
                Dim CountyRows As DataRow
                ReDim clients_county(dsCounty.Tables("County").Rows.Count - 1)
                ReDim allcounty(dsCounty.Tables("County").Rows.Count - 1)
                Kounter = 0
                For Each CountyRows In dsCounty.Tables("County").Rows
                    allcounty(Kounter) = CountyRows("item").ToString.Trim
                    clients_county(Kounter) = CountyRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCounty.Dispose()
            daCounty.Dispose()

            ' Load Client Location Array
            Dim daLoc As New OdbcDataAdapter
            Dim dsLoc As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.LOCATION'"
            Try
                oCmd.CommandText = tq
                daLoc.SelectCommand = oCmd
                daLoc.Fill(dsLoc, "Loc")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Location Codes")
            End Try
            If dsLoc.Tables("Loc").Rows.Count > 0 Then
                Dim LocRows As DataRow
                ReDim clients_location(dsLoc.Tables("Loc").Rows.Count - 1)
                Kounter = 0
                For Each LocRows In dsLoc.Tables("Loc").Rows
                    clients_location(Kounter) = LocRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsLoc.Dispose()
            daLoc.Dispose()

            ' Load Race array
            Dim daRace As New OdbcDataAdapter
            Dim dsRace As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'RACE'"
            Try
                oCmd.CommandText = tq
                daRace.SelectCommand = oCmd
                daRace.Fill(dsRace, "Race")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Racial Codes")
            End Try
            If dsRace.Tables("Race").Rows.Count > 0 Then
                Dim RaceRows As DataRow
                ReDim race(dsRace.Tables("Race").Rows.Count - 1)
                Kounter = 0
                For Each RaceRows In dsRace.Tables("Race").Rows
                    race(Kounter) = RaceRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsRace.Dispose()
            daRace.Dispose()

            ' Load Clients HomeWaiver Array
            Dim daCliWaiver As New OdbcDataAdapter
            Dim dsCliWaiver As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.HOMEWAIVER'"
            Try
                oCmd.CommandText = tq
                daCliWaiver.SelectCommand = oCmd
                daCliWaiver.Fill(dsCliWaiver, "CliWaiver")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Homewaiver Codes")
            End Try
            If dsCliWaiver.Tables("CliWaiver").Rows.Count > 0 Then
                Dim CliWaiverRows As DataRow
                ReDim clients_homewaiver(dsCliWaiver.Tables("CliWaiver").Rows.Count - 1)
                Kounter = 0
                For Each CliWaiverRows In dsCliWaiver.Tables("CliWaiver").Rows
                    clients_homewaiver(Kounter) = CliWaiverRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCliWaiver.Dispose()
            daCliWaiver.Dispose()

            'Load Reppayee Array
            Dim daPrePayee As New OdbcDataAdapter
            Dim dsPrePayee As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.REPPAYEE'"
            Try
                oCmd.CommandText = tq
                daPrePayee.SelectCommand = oCmd
                daPrePayee.Fill(dsPrePayee, "PrePayee")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Reppayee Codes")
            End Try
            If dsPrePayee.Tables("PrePayee").Rows.Count > 0 Then
                Dim PrePayeeRows As DataRow
                ReDim clients_reppayee(dsPrePayee.Tables("PrePayee").Rows.Count - 1)
                Kounter = 0
                For Each PrePayeeRows In dsPrePayee.Tables("PrePayee").Rows
                    clients_reppayee(Kounter) = PrePayeeRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsPrePayee.Dispose()
            daPrePayee.Dispose()

            ' Load Blood Type Array
            Dim daBloodType As New OdbcDataAdapter
            Dim dsBloodType As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.BLOODTYPE'"
            Try
                oCmd.CommandText = tq
                daBloodType.SelectCommand = oCmd
                daBloodType.Fill(dsBloodType, "BloodType")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Blood Type Codes")
            End Try
            If dsBloodType.Tables("BloodType").Rows.Count > 0 Then
                Dim BloodTypeRows As DataRow
                ReDim clients_bloodtype(dsBloodType.Tables("BloodType").Rows.Count - 1)
                Kounter = 0
                For Each BloodTypeRows In dsBloodType.Tables("BloodType").Rows
                    clients_bloodtype(Kounter) = BloodTypeRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsBloodType.Dispose()
            daBloodType.Dispose()

            ' Load EyeColor Array
            Dim daEyeColor As New OdbcDataAdapter
            Dim dsEyeColor As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.EYECOLOR'"
            Try
                oCmd.CommandText = tq
                daEyeColor.SelectCommand = oCmd
                daEyeColor.Fill(dsEyeColor, "EyeColor")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Eye Color Codes")
            End Try
            If dsEyeColor.Tables("EyeColor").Rows.Count > 0 Then
                Dim EyeColorRows As DataRow
                ReDim clients_eyecolor(dsEyeColor.Tables("EyeColor").Rows.Count - 1)
                Kounter = 0
                For Each EyeColorRows In dsEyeColor.Tables("EyeColor").Rows
                    clients_eyecolor(Kounter) = EyeColorRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsEyeColor.Dispose()
            daEyeColor.Dispose()

            ' Load HairColor Array
            Dim daHairColor As New OdbcDataAdapter
            Dim dsHairColor As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.HAIRCOLOR'"
            Try
                oCmd.CommandText = tq
                daHairColor.SelectCommand = oCmd
                daHairColor.Fill(dsHairColor, "HairColor")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Hair Color Codes")
            End Try
            If dsHairColor.Tables("HairColor").Rows.Count > 0 Then
                Dim HairColorRows As DataRow
                ReDim clients_haircolor(dsHairColor.Tables("HairColor").Rows.Count - 1)
                Kounter = 0
                For Each HairColorRows In dsHairColor.Tables("HairColor").Rows
                    clients_haircolor(Kounter) = HairColorRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsHairColor.Dispose()
            daHairColor.Dispose()

            ' Load Vision Array
            Dim daVision As New OdbcDataAdapter
            Dim dsVision As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.VISION'"
            Try
                oCmd.CommandText = tq
                daVision.SelectCommand = oCmd
                daVision.Fill(dsVision, "Vision")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Vision Codes")
            End Try
            If dsVision.Tables("Vision").Rows.Count > 0 Then
                Dim VisionRows As DataRow
                ReDim clients_vision(dsVision.Tables("Vision").Rows.Count - 1)
                Kounter = 0
                For Each VisionRows In dsVision.Tables("Vision").Rows
                    clients_vision(Kounter) = VisionRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsVision.Dispose()
            daVision.Dispose()

            ' Load Hearing Array
            Dim daHearing As New OdbcDataAdapter
            Dim dsHearing As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.HEARING'"
            Try
                oCmd.CommandText = tq
                daHearing.SelectCommand = oCmd
                daHearing.Fill(dsHearing, "Hearing")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Hearing Codes")
            End Try
            If dsHearing.Tables("Hearing").Rows.Count > 0 Then
                Dim HearingRows As DataRow
                ReDim clients_hearing(dsHearing.Tables("Hearing").Rows.Count - 1)
                Kounter = 0
                For Each HearingRows In dsHearing.Tables("Hearing").Rows
                    clients_hearing(Kounter) = HearingRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsHearing.Dispose()
            daHearing.Dispose()

            ' Load Health Array
            Dim daHealth As New OdbcDataAdapter
            Dim dsHealth As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.HEALTH'"
            Try
                oCmd.CommandText = tq
                daHealth.SelectCommand = oCmd
                daHealth.Fill(dsHealth, "Health")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Health Codes")
            End Try
            If dsHealth.Tables("Health").Rows.Count > 0 Then
                Dim HealthRows As DataRow
                ReDim clients_health(dsHealth.Tables("Health").Rows.Count - 1)
                Kounter = 0
                For Each HealthRows In dsHealth.Tables("Health").Rows
                    clients_health(Kounter) = HealthRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsHealth.Dispose()
            daHealth.Dispose()

            ' Load Seizure Array
            Dim daSeizure As New OdbcDataAdapter
            Dim dsSeizure As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.SEIZURE'"
            Try
                oCmd.CommandText = tq
                daSeizure.SelectCommand = oCmd
                daSeizure.Fill(dsSeizure, "Seizure")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Seizure Codes")
            End Try
            If dsSeizure.Tables("Seizure").Rows.Count > 0 Then
                Dim SeizureRows As DataRow
                ReDim clients_seizure(dsSeizure.Tables("Seizure").Rows.Count - 1)
                Kounter = 0
                For Each SeizureRows In dsSeizure.Tables("Seizure").Rows
                    clients_seizure(Kounter) = SeizureRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsSeizure.Dispose()
            daSeizure.Dispose()

            ' Load Commlvle Array
            Dim daCommlvle As New OdbcDataAdapter
            Dim dsCommlvle As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.COMMLVLE'"
            Try
                oCmd.CommandText = tq
                daCommlvle.SelectCommand = oCmd
                daCommlvle.Fill(dsCommlvle, "Commlvle")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Commlvle Codes")
            End Try
            If dsCommlvle.Tables("Commlvle").Rows.Count > 0 Then
                Dim CommlvleRows As DataRow
                ReDim clients_commlvle(dsCommlvle.Tables("Commlvle").Rows.Count - 1)
                Kounter = 0
                For Each CommlvleRows In dsCommlvle.Tables("Commlvle").Rows
                    clients_commlvle(Kounter) = CommlvleRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCommlvle.Dispose()
            daCommlvle.Dispose()

            ' Load CommMode Array
            Dim daCommMode As New OdbcDataAdapter
            Dim dsCommMode As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.COMMMODE'"
            Try
                oCmd.CommandText = tq
                daCommMode.SelectCommand = oCmd
                daCommMode.Fill(dsCommMode, "CommMode")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select CommMode Codes")
            End Try
            If dsCommMode.Tables("CommMode").Rows.Count > 0 Then
                Dim CommModeRows As DataRow
                ReDim clients_commmode(dsCommMode.Tables("CommMode").Rows.Count - 1)
                Kounter = 0
                For Each CommModeRows In dsCommMode.Tables("CommMode").Rows
                    clients_commmode(Kounter) = CommModeRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCommMode.Dispose()
            daCommMode.Dispose()

            ' Load Commlvlr Array
            Dim daCommlvlr As New OdbcDataAdapter
            Dim dsCommlvlr As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.COMMLVLR'"
            Try
                oCmd.CommandText = tq
                daCommlvlr.SelectCommand = oCmd
                daCommlvlr.Fill(dsCommlvlr, "Commlvlr")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Commlvlr Codes")
            End Try
            If dsCommlvlr.Tables("Commlvlr").Rows.Count > 0 Then
                Dim CommlvlrRows As DataRow
                ReDim clients_commlvlr(dsCommlvlr.Tables("Commlvlr").Rows.Count - 1)
                Kounter = 0
                For Each CommlvlrRows In dsCommlvlr.Tables("Commlvlr").Rows
                    clients_commlvlr(Kounter) = CommlvlrRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCommlvlr.Dispose()
            daCommlvlr.Dispose()

            ' Load Commmodr Array
            Dim daCommmodr As New OdbcDataAdapter
            Dim dsCommmodr As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.COMMMODR'"
            Try
                oCmd.CommandText = tq
                daCommmodr.SelectCommand = oCmd
                daCommmodr.Fill(dsCommmodr, "Commmodr")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Commmodr Codes")
            End Try
            If dsCommmodr.Tables("Commmodr").Rows.Count > 0 Then
                Dim CommmodrRows As DataRow
                ReDim clients_commodr(dsCommmodr.Tables("Commmodr").Rows.Count - 1)
                Kounter = 0
                For Each CommmodrRows In dsCommmodr.Tables("Commmodr").Rows
                    clients_commodr(Kounter) = CommmodrRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCommmodr.Dispose()
            daCommmodr.Dispose()

            ' Load Mentfunc Array
            Dim daMentfunc As New OdbcDataAdapter
            Dim dsMentfunc As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.MENTFUNC'"
            Try
                oCmd.CommandText = tq
                daMentfunc.SelectCommand = oCmd
                daMentfunc.Fill(dsMentfunc, "Mentfunc")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Mentfunc Codes")
            End Try
            If dsMentfunc.Tables("Mentfunc").Rows.Count > 0 Then
                Dim MentfuncRows As DataRow
                ReDim clients_mentfunc(dsMentfunc.Tables("Mentfunc").Rows.Count - 1)
                Kounter = 0
                For Each MentfuncRows In dsMentfunc.Tables("Mentfunc").Rows
                    clients_mentfunc(Kounter) = MentfuncRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsMentfunc.Dispose()
            daMentfunc.Dispose()

            ' Load Adapfunc Array
            Dim daAdapfunc As New OdbcDataAdapter
            Dim dsAdapfunc As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.ADAPFUNC'"
            Try
                oCmd.CommandText = tq
                daAdapfunc.SelectCommand = oCmd
                daAdapfunc.Fill(dsAdapfunc, "Adapfunc")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Adapfunc Codes")
            End Try
            If dsAdapfunc.Tables("Adapfunc").Rows.Count > 0 Then
                Dim AdapfuncRows As DataRow
                ReDim clients_adapfunc(dsAdapfunc.Tables("Adapfunc").Rows.Count - 1)
                Kounter = 0
                For Each AdapfuncRows In dsAdapfunc.Tables("Adapfunc").Rows
                    clients_adapfunc(Kounter) = AdapfuncRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsAdapfunc.Dispose()
            daAdapfunc.Dispose()

            ' Load Mobility Array
            Dim daMobility As New OdbcDataAdapter
            Dim dsMobility As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.MOBILITY'"
            Try
                oCmd.CommandText = tq
                daMobility.SelectCommand = oCmd
                daMobility.Fill(dsMobility, "Mobility")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Mobility Codes")
            End Try
            If dsMobility.Tables("Mobility").Rows.Count > 0 Then
                Dim MobilityRows As DataRow
                ReDim clients_mobility(dsMobility.Tables("Mobility").Rows.Count - 1)
                Kounter = 0
                For Each MobilityRows In dsMobility.Tables("Mobility").Rows
                    clients_mobility(Kounter) = MobilityRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsMobility.Dispose()
            daMobility.Dispose()

            ' Load Mobassist Array
            Dim daMobassist As New OdbcDataAdapter
            Dim dsMobassist As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.MOBASSIST'"
            Try
                oCmd.CommandText = tq
                daMobassist.SelectCommand = oCmd
                daMobassist.Fill(dsMobassist, "Mobassist")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Mobassist Codes")
            End Try
            If dsMobassist.Tables("Mobassist").Rows.Count > 0 Then
                Dim MobassistRows As DataRow
                ReDim clients_mobassist(dsMobassist.Tables("Mobassist").Rows.Count - 1)
                Kounter = 0
                For Each MobassistRows In dsMobassist.Tables("Mobassist").Rows
                    clients_mobassist(Kounter) = MobassistRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsMobassist.Dispose()
            daMobassist.Dispose()

            ' Load ArmHand Array
            Dim daArmHand As New OdbcDataAdapter
            Dim dsArmHand As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.ARMHAND'"
            Try
                oCmd.CommandText = tq
                daArmHand.SelectCommand = oCmd
                daArmHand.Fill(dsArmHand, "ArmHand")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select ArmHand Codes")
            End Try
            If dsArmHand.Tables("ArmHand").Rows.Count > 0 Then
                Dim ArmHandRows As DataRow
                ReDim clients_armhand(dsArmHand.Tables("ArmHand").Rows.Count - 1)
                Kounter = 0
                For Each ArmHandRows In dsArmHand.Tables("ArmHand").Rows
                    clients_armhand(Kounter) = ArmHandRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsArmHand.Dispose()
            daArmHand.Dispose()

            'Load VocaSkills Array
            Dim daVocaSkills As New OdbcDataAdapter
            Dim dsVocaSkills As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.VOCASKILLS'"
            Try
                oCmd.CommandText = tq
                daVocaSkills.SelectCommand = oCmd
                daVocaSkills.Fill(dsVocaSkills, "VocaSkills")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select VocaSkills Codes")
            End Try
            If dsVocaSkills.Tables("VocaSkills").Rows.Count > 0 Then
                Dim VocaSkillsRows As DataRow
                ReDim clients_vocaskills(dsVocaSkills.Tables("VocaSkills").Rows.Count - 1)
                Kounter = 0
                For Each VocaSkillsRows In dsVocaSkills.Tables("VocaSkills").Rows
                    clients_vocaskills(Kounter) = VocaSkillsRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsVocaSkills.Dispose()
            daVocaSkills.Dispose()

            ' Load Educalvl Array
            Dim daEducalvl As New OdbcDataAdapter
            Dim dsEducalvl As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.EDUCALVL'"
            Try
                oCmd.CommandText = tq
                daEducalvl.SelectCommand = oCmd
                daEducalvl.Fill(dsEducalvl, "Educalvl")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Educalvl Codes")
            End Try
            If dsEducalvl.Tables("Educalvl").Rows.Count > 0 Then
                Dim EducalvlRows As DataRow
                ReDim clients_educalvl(dsEducalvl.Tables("Educalvl").Rows.Count - 1)
                Kounter = 0
                For Each EducalvlRows In dsEducalvl.Tables("Educalvl").Rows
                    clients_educalvl(Kounter) = EducalvlRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsEducalvl.Dispose()
            daEducalvl.Dispose()

            ' Load Social Array
            Dim daSocial As New OdbcDataAdapter
            Dim dsSocial As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.SOCIAL'"
            Try
                oCmd.CommandText = tq
                daSocial.SelectCommand = oCmd
                daSocial.Fill(dsSocial, "Social")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Social Codes")
            End Try
            If dsSocial.Tables("Social").Rows.Count > 0 Then
                Dim SocialRows As DataRow
                ReDim clients_social(dsSocial.Tables("Social").Rows.Count - 1)
                Kounter = 0
                For Each SocialRows In dsSocial.Tables("Social").Rows
                    clients_social(Kounter) = SocialRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsSocial.Dispose()
            daSocial.Dispose()

            ' Load Transfer Array
            Dim daTransfer As New OdbcDataAdapter
            Dim dsTransfer As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.TRANSFER'"
            Try
                oCmd.CommandText = tq
                daTransfer.SelectCommand = oCmd
                daTransfer.Fill(dsTransfer, "Transfer")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Transfer Codes")
            End Try
            If dsTransfer.Tables("Transfer").Rows.Count > 0 Then
                Dim TransferRows As DataRow
                ReDim clients_transfer(dsTransfer.Tables("Transfer").Rows.Count - 1)
                Kounter = 0
                For Each TransferRows In dsTransfer.Tables("Transfer").Rows
                    clients_transfer(Kounter) = TransferRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsTransfer.Dispose()
            daTransfer.Dispose()

            ' Load Toilet Array
            Dim daToilet As New OdbcDataAdapter
            Dim dsToilet As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.TOILET'"
            Try
                oCmd.CommandText = tq
                daToilet.SelectCommand = oCmd
                daToilet.Fill(dsToilet, "Toilet")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Toilet Codes")
            End Try
            If dsToilet.Tables("Toilet").Rows.Count > 0 Then
                Dim ToiletRows As DataRow
                ReDim clients_toilet(dsToilet.Tables("Toilet").Rows.Count - 1)
                Kounter = 0
                For Each ToiletRows In dsToilet.Tables("Toilet").Rows
                    clients_toilet(Kounter) = ToiletRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsToilet.Dispose()
            daToilet.Dispose()

            ' Load Eating Array
            Dim daEating As New OdbcDataAdapter
            Dim dsEating As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.EATING'"
            Try
                oCmd.CommandText = tq
                daEating.SelectCommand = oCmd
                daEating.Fill(dsEating, "Eating")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Eating Codes")
            End Try
            If dsEating.Tables("Eating").Rows.Count > 0 Then
                Dim EatingRows As DataRow
                ReDim clients_eating(dsEating.Tables("Eating").Rows.Count - 1)
                Kounter = 0
                For Each EatingRows In dsEating.Tables("Eating").Rows
                    clients_eating(Kounter) = EatingRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsEating.Dispose()
            daEating.Dispose()

            ' Load Meal Array
            Dim daMeal As New OdbcDataAdapter
            Dim dsMeal As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.MEAL'"
            Try
                oCmd.CommandText = tq
                daMeal.SelectCommand = oCmd
                daMeal.Fill(dsMeal, "Meal")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Meal Codes")
            End Try
            If dsMeal.Tables("Meal").Rows.Count > 0 Then
                Dim MealRows As DataRow
                ReDim clients_meal(dsMeal.Tables("Meal").Rows.Count - 1)
                Kounter = 0
                For Each MealRows In dsMeal.Tables("Meal").Rows
                    clients_meal(Kounter) = MealRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsMeal.Dispose()
            daMeal.Dispose()

            ' Load Bathing Array
            Dim daBathing As New OdbcDataAdapter
            Dim dsBathing As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.BATHING'"
            Try
                oCmd.CommandText = tq
                daBathing.SelectCommand = oCmd
                daBathing.Fill(dsBathing, "Bathing")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Bathing Codes")
            End Try
            If dsBathing.Tables("Bathing").Rows.Count > 0 Then
                Dim BathingRows As DataRow
                ReDim clients_bathing(dsBathing.Tables("Bathing").Rows.Count - 1)
                Kounter = 0
                For Each BathingRows In dsBathing.Tables("Bathing").Rows
                    clients_bathing(Kounter) = BathingRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsBathing.Dispose()
            daBathing.Dispose()

            ' Load Dressing Array
            Dim daDressing As New OdbcDataAdapter
            Dim dsDressing As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.DRESSING'"
            Try
                oCmd.CommandText = tq
                daDressing.SelectCommand = oCmd
                daDressing.Fill(dsDressing, "Dressing")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Dressing Codes")
            End Try
            If dsDressing.Tables("Dressing").Rows.Count > 0 Then
                Dim DressingRows As DataRow
                ReDim clients_dressing(dsDressing.Tables("Dressing").Rows.Count - 1)
                Kounter = 0
                For Each DressingRows In dsDressing.Tables("Dressing").Rows
                    clients_dressing(Kounter) = DressingRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsDressing.Dispose()
            daDressing.Dispose()

            ' Load Grooming Array
            Dim daGrooming As New OdbcDataAdapter
            Dim dsGrooming As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.GROOMING'"
            Try
                oCmd.CommandText = tq
                daGrooming.SelectCommand = oCmd
                daGrooming.Fill(dsGrooming, "Grooming")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Grooming Codes")
            End Try
            If dsGrooming.Tables("Grooming").Rows.Count > 0 Then
                Dim GroomingRows As DataRow
                ReDim clients_grooming(dsGrooming.Tables("Grooming").Rows.Count - 1)
                Kounter = 0
                For Each GroomingRows In dsGrooming.Tables("Grooming").Rows
                    clients_grooming(Kounter) = GroomingRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsGrooming.Dispose()
            daGrooming.Dispose()

            ' Load Language Array
            Dim daLanguage As New OdbcDataAdapter
            Dim dsLanguage As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'LANGUAGE'"
            Try
                oCmd.CommandText = tq
                daLanguage.SelectCommand = oCmd
                daLanguage.Fill(dsLanguage, "Language")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Language Codes")
            End Try
            If dsLanguage.Tables("Language").Rows.Count > 0 Then
                Dim LanguageRows As DataRow
                ReDim language(dsLanguage.Tables("Language").Rows.Count - 1)
                Kounter = 0
                For Each LanguageRows In dsLanguage.Tables("Language").Rows
                    language(Kounter) = LanguageRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsLanguage.Dispose()
            daLanguage.Dispose()

            ' Load Intakestat Array
            Dim daIntakestat As New OdbcDataAdapter
            Dim dsIntakestat As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.INTAKESTAT'"
            Try
                oCmd.CommandText = tq
                daIntakestat.SelectCommand = oCmd
                daIntakestat.Fill(dsIntakestat, "Intakestat")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Intakestat Codes")
            End Try
            If dsIntakestat.Tables("Intakestat").Rows.Count > 0 Then
                Dim IntakestatRows As DataRow
                ReDim clients_intakstat(dsIntakestat.Tables("Intakestat").Rows.Count - 1)
                Kounter = 0
                For Each IntakestatRows In dsIntakestat.Tables("Intakestat").Rows
                    clients_intakstat(Kounter) = IntakestatRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsIntakestat.Dispose()
            daIntakestat.Dispose()

            ' Load Provision Array
            Dim daProvision As New OdbcDataAdapter
            Dim dsProvision As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'CLIENTS.PROVISION'"
            Try
                oCmd.CommandText = tq
                daProvision.SelectCommand = oCmd
                daProvision.Fill(dsProvision, "Provision")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Provision Codes")
            End Try
            If dsProvision.Tables("Provision").Rows.Count > 0 Then
                Dim ProvisionRows As DataRow
                ReDim clients_provision(dsProvision.Tables("Provision").Rows.Count - 1)
                Kounter = 0
                For Each ProvisionRows In dsProvision.Tables("Provision").Rows
                    clients_provision(Kounter) = ProvisionRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsProvision.Dispose()
            daProvision.Dispose()

            ' Load Bfrequency Array
            Dim daBfrequency As New OdbcDataAdapter
            Dim dsBfrequency As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'BFREQUENCY'"
            Try
                oCmd.CommandText = tq
                daBfrequency.SelectCommand = oCmd
                daBfrequency.Fill(dsBfrequency, "Bfrequency")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Bfrequency Codes")
            End Try
            If dsBfrequency.Tables("Bfrequency").Rows.Count > 0 Then
                Dim BfrequencyRows As DataRow
                ReDim bfrequency(dsBfrequency.Tables("Bfrequency").Rows.Count - 1)
                Kounter = 0
                For Each BfrequencyRows In dsBfrequency.Tables("Bfrequency").Rows
                    bfrequency(Kounter) = BfrequencyRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsBfrequency.Dispose()
            daBfrequency.Dispose()

            ' Load Bseverity Array
            Dim daBseverity As New OdbcDataAdapter
            Dim dsBseverity As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'BSEVERITY'"
            Try
                oCmd.CommandText = tq
                daBseverity.SelectCommand = oCmd
                daBseverity.Fill(dsBseverity, "Bseverity")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Bseverity Codes")
            End Try
            If dsBseverity.Tables("Bseverity").Rows.Count > 0 Then
                Dim BseverityRows As DataRow
                ReDim bseverity(dsBseverity.Tables("Bseverity").Rows.Count - 1)
                Kounter = 0
                For Each BseverityRows In dsBseverity.Tables("Bseverity").Rows
                    bseverity(Kounter) = BseverityRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsBseverity.Dispose()
            daBseverity.Dispose()

            ' Load Route Array
            Dim daRoute As New OdbcDataAdapter
            Dim dsRoute As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'MEDS.ROUTE'"
            Try
                oCmd.CommandText = tq
                daRoute.SelectCommand = oCmd
                daRoute.Fill(dsRoute, "Route")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Route Codes")
            End Try
            If dsRoute.Tables("Route").Rows.Count > 0 Then
                Dim RouteRows As DataRow
                ReDim meds_route(dsRoute.Tables("Route").Rows.Count - 1)
                Kounter = 0
                For Each RouteRows In dsRoute.Tables("Route").Rows
                    meds_route(Kounter) = RouteRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsRoute.Dispose()
            daRoute.Dispose()

            ' Load AI.Nature Array
            Dim daNature As New OdbcDataAdapter
            Dim dsNature As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.NATURE'"
            Try
                oCmd.CommandText = tq
                daNature.SelectCommand = oCmd
                daNature.Fill(dsNature, "Nature")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select AI.Nature Codes")
            End Try
            If dsNature.Tables("Nature").Rows.Count > 0 Then
                Dim NatureRows As DataRow
                ReDim ai_nature(dsNature.Tables("Nature").Rows.Count - 1)
                Kounter = 0
                For Each NatureRows In dsNature.Tables("Nature").Rows
                    ai_nature(Kounter) = NatureRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsNature.Dispose()
            daNature.Dispose()

            ' Load AI_INJUR.Severity Array
            Dim daSeverity As New OdbcDataAdapter
            Dim dsSeverity As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI_INJUR.SEVERITY'"
            Try
                oCmd.CommandText = tq
                daSeverity.SelectCommand = oCmd
                daSeverity.Fill(dsSeverity, "Severity")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select AI_INJUR.Severity Codes")
            End Try
            If dsSeverity.Tables("Severity").Rows.Count > 0 Then
                Dim SeverityRows As DataRow
                ReDim ai_injur_severity(dsSeverity.Tables("Severity").Rows.Count - 1)
                Kounter = 0
                For Each SeverityRows In dsSeverity.Tables("Severity").Rows
                    ai_injur_severity(Kounter) = SeverityRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsSeverity.Dispose()
            daSeverity.Dispose()

            ' Load AI_INJUR.Bodypart Array
            Dim daBodypart As New OdbcDataAdapter
            Dim dsBodypart As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI_INJUR.BODYPART'"
            Try
                oCmd.CommandText = tq
                daBodypart.SelectCommand = oCmd
                daBodypart.Fill(dsBodypart, "Bodypart")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select AI_INJUR.Bodypart Codes")
            End Try
            If dsBodypart.Tables("Bodypart").Rows.Count > 0 Then
                Dim BodypartRows As DataRow
                ReDim ai_injur_bodypart(dsBodypart.Tables("Bodypart").Rows.Count - 1)
                Kounter = 0
                For Each BodypartRows In dsBodypart.Tables("Bodypart").Rows
                    ai_injur_bodypart(Kounter) = BodypartRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsBodypart.Dispose()
            daBodypart.Dispose()

            ' Load AI_INJUR.Injurytype Array
            Dim daInjurytype As New OdbcDataAdapter
            Dim dsInjurytype As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI_INJUR.INJURYTYPE'"
            Try
                oCmd.CommandText = tq
                daInjurytype.SelectCommand = oCmd
                daInjurytype.Fill(dsInjurytype, "Injurytype")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select AI_INJUR.Injurytype Codes")
            End Try
            If dsInjurytype.Tables("Injurytype").Rows.Count > 0 Then
                Dim InjurytypeRows As DataRow
                ReDim ai_injur_injury(dsInjurytype.Tables("Injurytype").Rows.Count - 1)
                Kounter = 0
                For Each InjurytypeRows In dsInjurytype.Tables("Injurytype").Rows
                    ai_injur_injury(Kounter) = InjurytypeRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsInjurytype.Dispose()
            daInjurytype.Dispose()
            'asort(ai_injur_injury)

            ' Load Discipline Array
            Dim daDiscipline As New OdbcDataAdapter
            Dim dsDiscipline As New DataSet
            tq = "select item from piklist where fieldd='DISCIPLINE'"
            Try
                oCmd.CommandText = tq
                daDiscipline.SelectCommand = oCmd
                daDiscipline.Fill(dsDiscipline, "Discipline")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Discipline Codes")
            End Try
            If dsDiscipline.Tables("Discipline").Rows.Count > 0 Then
                Dim DisciplineRows As DataRow
                ReDim alldisc(dsDiscipline.Tables("Discipline").Rows.Count - 1)
                Kounter = 0
                For Each DisciplineRows In dsDiscipline.Tables("Discipline").Rows
                    alldisc(Kounter) = DisciplineRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsDiscipline.Dispose()
            daDiscipline.Dispose()
            'asort(alldisc)

            '' Load County Array
            'Dim daCounty As New OdbcDataAdapter
            'Dim dsCounty As New DataSet
            'tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd='CLIENTS.COUNTY'"
            'Try
            '    oCmd.CommandText = tq
            '    daCounty.SelectCommand = oCmd
            '    daCounty.Fill(dsCounty, "County")
            'Catch ex As Exception
            '    MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select County Codes")
            'End Try
            'If dsCounty.Tables("County").Rows.Count > 0 Then
            '    Dim CountyRows As DataRow
            '    ReDim allcounty(dsCounty.Tables("County").Rows.Count - 1)
            '    Kounter = 0
            '    For Each CountyRows In dsCounty.Tables("County").Rows
            '        allcounty(Kounter) = dsCounty("item").tostring.trim
            '        Kounter = Kounter + 1
            '    Next
            'End If
            'dsCounty.Dispose()
            'daCounty.Dispose()

            ' Load Domain Array
            Dim daDomain As New OdbcDataAdapter
            Dim dsDomain As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd='ASSISDEV.DOMAIN'"
            Try
                oCmd.CommandText = tq
                daDomain.SelectCommand = oCmd
                daDomain.Fill(dsDomain, "Domain")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Domain Codes")
            End Try
            If dsDomain.Tables("Domain").Rows.Count > 0 Then
                Dim DomainRows As DataRow
                ReDim alldomans(dsDomain.Tables("Domain").Rows.Count - 1)
                Kounter = 0
                For Each DomainRows In dsDomain.Tables("Domain").Rows
                    alldomans(Kounter) = DomainRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsDomain.Dispose()
            daDomain.Dispose()

            ' Load Progloc Array
            Dim daProgloc As New OdbcDataAdapter
            Dim dsProgloc As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd= 'ENROLL.PROGLOC'"
            Try
                oCmd.CommandText = tq
                daProgloc.SelectCommand = oCmd
                daProgloc.Fill(dsProgloc, "Progloc")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Progloc Codes")
            End Try
            If dsProgloc.Tables("Progloc").Rows.Count > 0 Then
                Dim ProglocRows As DataRow
                ReDim enrollprogloc(dsProgloc.Tables("Progloc").Rows.Count - 1)
                Kounter = 0
                For Each ProglocRows In dsProgloc.Tables("Progloc").Rows
                    enrollprogloc(Kounter) = ProglocRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsProgloc.Dispose()
            daProgloc.Dispose()

            ' Load Status Array
            Dim daStatus As New OdbcDataAdapter
            Dim dsStatus As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd= 'ENROLL.STATUS'"
            Try
                oCmd.CommandText = tq
                daStatus.SelectCommand = oCmd
                daStatus.Fill(dsStatus, "Status")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select ENROLL.Status Codes")
            End Try
            If dsStatus.Tables("Status").Rows.Count > 0 Then
                Dim StatusRows As DataRow
                ReDim enroll_status(dsStatus.Tables("Status").Rows.Count - 1)
                Kounter = 0
                For Each StatusRows In dsStatus.Tables("Status").Rows
                    enroll_status(Kounter) = StatusRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsStatus.Dispose()
            daStatus.Dispose()

            ' Load Progtype Array
            Dim daProgtype As New OdbcDataAdapter
            Dim dsProgtype As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where upper(fieldd)='ENROLL.PROGTYPE'"
            Try
                oCmd.CommandText = tq
                daProgtype.SelectCommand = oCmd
                daProgtype.Fill(dsProgtype, "Progtype")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select ENROLL.Progtype Codes")
            End Try
            If dsProgtype.Tables("Progtype").Rows.Count > 0 Then
                Dim ProgtypeRows As DataRow
                ReDim progtypes(dsProgtype.Tables("Progtype").Rows.Count - 1)
                Kounter = 0
                For Each ProgtypeRows In dsProgtype.Tables("Progtype").Rows
                    progtypes(Kounter) = ProgtypeRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsProgtype.Dispose()
            daProgtype.Dispose()

            ' Load Month Array
            Dim daMonth As New OdbcDataAdapter
            Dim dsMonth As New DataSet
            tq = "select code from piklist where fieldd='MONTH'"
            Try
                oCmd.CommandText = tq
                daMonth.SelectCommand = oCmd
                daMonth.Fill(dsMonth, "Month")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Month Codes")
            End Try
            If dsMonth.Tables("Month").Rows.Count > 0 Then
                Dim MonthRows As DataRow
                ReDim allmonth(dsMonth.Tables("Month").Rows.Count - 1)
                Kounter = 0
                For Each MonthRows In dsMonth.Tables("Month").Rows
                    allmonth(Kounter) = MonthRows("code").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsMonth.Dispose()
            daMonth.Dispose()

            ' Load Provtype Array
            Dim daProvtype As New OdbcDataAdapter
            Dim dsProvtype As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd='PROVIDER.PROVTYPE'"
            Try
                oCmd.CommandText = tq
                daProvtype.SelectCommand = oCmd
                daProvtype.Fill(dsProvtype, "Provtype")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select PROVIDER.Provtype Codes")
            End Try
            If dsProvtype.Tables("Provtype").Rows.Count > 0 Then
                Dim ProvtypeRows As DataRow
                ReDim provtypes(dsProvtype.Tables("Provtype").Rows.Count - 1)
                Kounter = 0
                For Each ProvtypeRows In dsProvtype.Tables("Provtype").Rows
                    provtypes(Kounter) = ProvtypeRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsProvtype.Dispose()
            daProvtype.Dispose()

            ' Load SCHEDULE.Location Array
            Dim daLocation As New OdbcDataAdapter
            Dim dsLocation As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd='SCHEDULE.LOCATION' order by item"
            Try
                oCmd.CommandText = tq
                daLocation.SelectCommand = oCmd
                daLocation.Fill(dsLocation, "Location")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select SCHEDULE.Location Codes")
            End Try
            If dsLocation.Tables("Location").Rows.Count > 0 Then
                Dim LocationRows As DataRow
                ReDim schedloc(dsLocation.Tables("Location").Rows.Count - 1)
                Kounter = 0
                For Each LocationRows In dsLocation.Tables("Location").Rows
                    schedloc(Kounter) = LocationRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsLocation.Dispose()
            daLocation.Dispose()

            ' Load MEDS.Freq Array
            Dim daFreq As New OdbcDataAdapter
            Dim dsFreq As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd= 'MEDS.FREQ'"
            Try
                oCmd.CommandText = tq
                daFreq.SelectCommand = oCmd
                daFreq.Fill(dsFreq, "Freq")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select MEDS.Freq Codes")
            End Try
            If dsFreq.Tables("Freq").Rows.Count > 0 Then
                Dim FreqRows As DataRow
                ReDim meds_freq(dsFreq.Tables("Freq").Rows.Count - 1)
                Kounter = 0
                For Each FreqRows In dsFreq.Tables("Freq").Rows
                    meds_freq(Kounter) = FreqRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsFreq.Dispose()
            daFreq.Dispose()

            ' Load MEDS.Dosage Array
            Dim daDosage As New OdbcDataAdapter
            Dim dsDosage As New DataSet
            tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd= 'MEDS.DOSAGE'"
            Try
                oCmd.CommandText = tq
                daDosage.SelectCommand = oCmd
                daDosage.Fill(dsDosage, "Dosage")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select MEDS.Dosage Codes")
            End Try
            If dsDosage.Tables("Dosage").Rows.Count > 0 Then
                Dim DosageRows As DataRow
                ReDim meds_dosage(dsDosage.Tables("Dosage").Rows.Count - 1)
                Kounter = 0
                For Each DosageRows In dsDosage.Tables("Dosage").Rows
                    meds_dosage(Kounter) = DosageRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsDosage.Dispose()
            daDosage.Dispose()

            ' Load Marital Array
            Dim daMarital As New OdbcDataAdapter
            Dim dsMarital As New DataSet
            tq = "select item from piklist where fieldd='MARITAL'"
            Try
                oCmd.CommandText = tq
                daMarital.SelectCommand = oCmd
                daMarital.Fill(dsMarital, "Marital")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Marital Codes")
            End Try
            If dsMarital.Tables("Marital").Rows.Count > 0 Then
                Dim MaritalRows As DataRow
                ReDim marry(dsMarital.Tables("Marital").Rows.Count - 1)
                Kounter = 0
                For Each MaritalRows In dsMarital.Tables("Marital").Rows
                    marry(Kounter) = MaritalRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsMarital.Dispose()
            daMarital.Dispose()

            ' Load eventlog.Category Array
            Dim daCategory As New OdbcDataAdapter
            Dim dsCategory As New DataSet
            tq = "select item from piklist where fieldd='eventlog.category'"
            Try
                oCmd.CommandText = tq
                daCategory.SelectCommand = oCmd
                daCategory.Fill(dsCategory, "Category")
            Catch ex As Exception
                MsgBox("Error: Unable to access Piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select EVENTLOG.Category Codes")
            End Try
            If dsCategory.Tables("Category").Rows.Count > 0 Then
                Dim CategoryRows As DataRow
                ReDim allcats(dsCategory.Tables("Category").Rows.Count - 1)
                Kounter = 0
                For Each CategoryRows In dsCategory.Tables("Category").Rows
                    allcats(Kounter) = CategoryRows("item").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsCategory.Dispose()
            daCategory.Dispose()

        End If
        If permitted("PROVIDER", "SELECT") Then

            'Load Provider Array
            Dim daProvider As New OdbcDataAdapter
            Dim dsProvider As New DataSet
            tq = "select name from provider"
            Try
                oCmd.CommandText = tq
                daProvider.SelectCommand = oCmd
                daProvider.Fill(dsProvider, "Provider")
            Catch ex As Exception
                MsgBox("Error: Unable to access Provider table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Provider Names")
            End Try
            If dsProvider.Tables("Provider").Rows.Count > 0 Then
                Dim ProviderRows As DataRow
                ReDim allprov(dsProvider.Tables("Provider").Rows.Count - 1)
                Kounter = 0
                For Each ProviderRows In dsProvider.Tables("Provider").Rows
                    allprov(Kounter) = ProviderRows("name").ToString.Trim
                    Kounter = Kounter + 1
                Next
            End If
            dsProvider.Dispose()
            daProvider.Dispose()

        Else
            allprov(0) = ""
        End If

        dropconn(oConnection)
        RebuildAllProviders()
    End Sub
    Public Sub RebuildAllProviders()
        Dim oConnection As New OdbcConnection(strconn)
        getconn()
        Dim daProvList As New OdbcDataAdapter
        Dim dsProvList As New DataSet
        If permitted("PROVIDER", "SELECT") Then
            Dim pq As String = "select name, prov_key, providerno from provider order by name"
            Try
                oCmd.CommandText = pq
                daProvList.SelectCommand = oCmd
                daProvList.Fill(dsProvList, "provlist")
            Catch ex As Exception
                MsgBox("Error: Unable to access Provider table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Provider Names")
            End Try
            If dsProvList.Tables(0).Rows.Count > 0 Then
                ReDim AllProviders(dsProvList.Tables(0).Rows.Count - 1)
                Dim z As Integer
                For z = 0 To dsProvList.Tables(0).Rows.Count - 1
                    AllProviders(z).ProvName = dsProvList.Tables(0).Rows(z)(0).Trim 'oProvlist.fields("name").value
                    AllProviders(z).ProvKey = dsProvList.Tables(0).Rows(z)(1) 'oProvlist.fields("prov_key").value
                    AllProviders(z).ProvNo = dsProvList.Tables(0).Rows(z)(2).Trim 'oProvlist.fields("providerno").value
                Next
            Else
                ReDim AllProviders(0)
                AllProviders(0).ProvNo = ""
                AllProviders(0).ProvName = ""
                AllProviders(0).ProvKey = 0
            End If
            dsProvList.Clear()
            dsProvList.Dispose()
            daProvList.Dispose()
        End If
        dropconn(oConnection)

    End Sub
    Public Sub ReAxis()
        Dim tq As String
        Dim z As Integer
        If permitted("DSM4", "SELECT") Then
            Dim daDSM4 As New OdbcDataAdapter
            Dim dsDSM4 As New DataSet
            tq = "select title,code from dsm4 where axis='1'"
            Try
                oCmd.CommandText = tq
                daDSM4.SelectCommand = oCmd
                daDSM4.Fill(dsDSM4, "DSM4")
            Catch ex As Exception
                MsgBox("Error: Unable to access DSM4 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Provider Names")
            End Try
            If dsDSM4.Tables("DSM4").Rows.Count > 0 Then
                Dim DSM4Rows As DataRow
                ReDim Axis1(dsDSM4.Tables("DSM4").Rows.Count, 1)
                Axis1(0, 0) = "Select from Axis I"
                Axis1(0, 1) = ""
                z = 1
                For Each DSM4Rows In dsDSM4.Tables("DSM4").Rows
                    Axis1(z, 0) = DSM4Rows("title").ToString.Trim
                    Axis1(z, 1) = DSM4Rows("code").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim Axis1(0, 1)
                Axis1(0, 0) = "Select from Axis I"
                Axis1(0, 1) = ""
            End If
            dsDSM4.Clear()
            dsDSM4.Dispose()
            dsDSM4 = Nothing
            daDSM4.Dispose()
            daDSM4 = Nothing
        Else
            ReDim Axis1(0, 1)
            Axis1(0, 0) = "Select from Axis I"
            Axis1(0, 1) = ""
        End If
        If permitted("DSM4", "SELECT") Then
            Dim daDSM4 As New OdbcDataAdapter
            Dim dsDSM4 As New DataSet
            tq = "select title,code from dsm4 where axis='2'"
            Try
                oCmd.CommandText = tq
                daDSM4.SelectCommand = oCmd
                daDSM4.Fill(dsDSM4, "DSM4")
            Catch ex As Exception
                MsgBox("Error: Unable to access DSM4 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Provider Names")
            End Try
            If dsDSM4.Tables("DSM4").Rows.Count > 0 Then
                Dim DSM4Rows As DataRow
                ReDim Axis2(dsDSM4.Tables("DSM4").Rows.Count, 1)
                Axis2(0, 0) = "Select from Axis II"
                Axis2(0, 1) = ""
                z = 1
                For Each DSM4Rows In dsDSM4.Tables("DSM4").Rows
                    Axis2(z, 0) = DSM4Rows("title").ToString.Trim
                    Axis2(z, 1) = DSM4Rows("code").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim Axis2(0, 1)
                Axis2(0, 0) = "Select from Axis II"
                Axis2(0, 1) = ""
            End If
            dsDSM4.Clear()
            dsDSM4.Dispose()
            dsDSM4 = Nothing
            daDSM4.Dispose()
            daDSM4 = Nothing
        Else
            ReDim Axis2(0, 1)
            Axis2(0, 0) = "Select from Axis II"
            Axis2(0, 1) = ""
        End If
        If permitted("ICD9", "SELECT") Then
            Dim daDSM4 As New OdbcDataAdapter
            Dim dsDSM4 As New DataSet
            tq = "select title,code from icd9"
            Try
                oCmd.CommandText = tq
                daDSM4.SelectCommand = oCmd
                daDSM4.Fill(dsDSM4, "DSM4")
            Catch ex As Exception
                MsgBox("Error: Unable to access DSM4 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Provider Names")
            End Try
            If dsDSM4.Tables("DSM4").Rows.Count > 0 Then
                Dim DSM4Rows As DataRow
                ReDim Axis3(dsDSM4.Tables("DSM4").Rows.Count, 1)
                Axis3(0, 0) = "Select from Axis III"
                Axis3(0, 1) = ""
                z = 1
                For Each DSM4Rows In dsDSM4.Tables("DSM4").Rows
                    Axis3(z, 0) = DSM4Rows("title").ToString.Trim
                    Axis3(z, 1) = DSM4Rows("code").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim Axis3(0, 1)
                Axis3(0, 0) = "Select from Axis III"
                Axis3(0, 1) = ""
            End If
            dsDSM4.Clear()
            dsDSM4.Dispose()
            dsDSM4 = Nothing
            daDSM4.Dispose()
            daDSM4 = Nothing
        Else
            ReDim Axis3(0, 1)
            Axis3(0, 0) = "Select from Axis III"
            Axis3(0, 1) = ""
        End If
        If permitted("DSM4", "SELECT") Then
            Dim daDSM4 As New OdbcDataAdapter
            Dim dsDSM4 As New DataSet
            tq = "select title from dsm4 where axis='4'"
            Try
                oCmd.CommandText = tq
                daDSM4.SelectCommand = oCmd
                daDSM4.Fill(dsDSM4, "DSM4")
            Catch ex As Exception
                MsgBox("Error: Unable to access DSM4 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Provider Names")
            End Try
            If dsDSM4.Tables("DSM4").Rows.Count > 0 Then
                Dim DSM4Rows As DataRow
                ReDim Axis4(dsDSM4.Tables("DSM4").Rows.Count)
                Axis4(0) = "Select from Axis IV"
                z = 1
                For Each DSM4Rows In dsDSM4.Tables("DSM4").Rows
                    Axis4(z) = DSM4Rows("title").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim Axis4(0)
                Axis4(0) = "Select from Axis IV"
            End If
            dsDSM4.Clear()
            dsDSM4.Dispose()
            dsDSM4 = Nothing
            daDSM4.Dispose()
            daDSM4 = Nothing
        Else
            ReDim Axis4(0)
            Axis4(0) = "Select from Axis IV"
        End If

    End Sub
    Public Function UseCustTerms(ByVal b4 As String) As String
        If b4.IndexOf("Personal Goal") > 0 Then
            b4 = b4.Replace("Personal Goals", refertogoal.Trim)
        End If
        If b4.IndexOf("Training Objectives") > 0 Then
            b4 = b4.Replace("Training Objectives", mkplural(refertotrain.Trim))
        End If
        If b4.IndexOf("Training Objective") > 0 Then
            b4 = b4.Replace("Training Objective", refertotrain.Trim)
        End If
        If b4.IndexOf("Service Objective") > 0 Then
            b4 = b4.Replace("Service Objective", refertoserv.Trim)
        End If
        If b4.IndexOf("Objective") > 0 Then
            b4 = b4.Replace("Objective", refertoobj.Trim)
        End If
        If b4.IndexOf("Progress Step") > 0 Then
            b4 = b4.Replace("Progress Step", refertostep.Trim)
        End If
        If b4.IndexOf("Step") > 0 Then
            b4 = b4.Replace("Step", refertostep.Trim)
        End If
        Return b4.Trim

    End Function
    Public Function getconn() As OdbcConnection
        Dim oConnection As New OdbcConnection(strconn)
        Try
            oConnection.Open()
            oCmd = oConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Create Connection")
        End Try
        Return oConnection
    End Function
    Public Function dropconn(ByVal oConnection As OdbcConnection)
        Try
            oConnection.Close()
        Catch ex As Exception
            MsgBox("Error: Unable to close connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Close Connection")
        End Try
    End Function

    'Public Sub ResizeMe(ByRef sender As Object, ByVal Myself As Object, ByVal z As Integer)
    '    Dim makeit As Single
    '    Dim i As Integer
    '    Dim FoundFont As Boolean
    '    If PPSMainForm.WindowState <> FormWindowState.Minimized Then

    '        If sender.GetType.Name = "PictureBox" Then
    '            sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '            sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '            sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '            sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '        ElseIf sender.GetType.Name = "TabControl" Then
    '            sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '            sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '            sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '            sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '            Dim YY, zz As Integer
    '            For YY = 0 To sender.TabPages.Count - 1
    '                sender.TabPages(YY).Height = sender.TabPages(YY).Height * (Myself.ClientSize.Height / Myself.origHeight)
    '                sender.TabPages(YY).Top = sender.TabPages(YY).Top * (Myself.ClientSize.Height / Myself.origHeight)
    '                sender.TabPages(YY).Width = sender.TabPages(YY).Width * (Myself.ClientSize.Width / Myself.origWidth)
    '                sender.TabPages(YY).Left = sender.TabPages(YY).Left * (Myself.ClientSize.Width / Myself.origWidth)
    '                'Try
    '                'makeit = sender.TabPages(YY).ControlFontSizes(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '                makeit = Myself.ControlFontSizes(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '                FoundFont = False
    '                Try
    '                    i = (PPSFontRay.getlength(0))
    '                Catch ex As Exception
    '                    ReDim PPSFontRay(0, 1)
    '                    PPSFontRay(0, 1) = 0
    '                End Try
    '                If PPSFontRay.getlength(0) > 0 Then
    '                    For i = 0 To PPSFontRay.getlength(0) - 1
    '                        If PPSFontRay(i, 1) = makeit Then
    '                            sender.TabPages(YY).Font = PPSFontRay(i, 0)
    '                            FoundFont = True
    '                        End If
    '                    Next
    '                End If
    '                If FoundFont = False Then
    '                    If PPSFontRay(0, 1) > 0 Then
    '                        Dim HolderRay(PPSFontRay.getlength(0) - 1, PPSFontRay.getlength(1) - 1)
    '                        For i = 0 To PPSFontRay.getlength(0) - 1
    '                            HolderRay(i, 0) = PPSFontRay(i, 0)
    '                            HolderRay(i, 1) = PPSFontRay(i, 1)
    '                        Next
    '                        ReDim PPSFontRay(PPSFontRay.getlength(0), 1)
    '                        For i = 0 To HolderRay.GetLength(0) - 1
    '                            PPSFontRay(i, 0) = HolderRay(i, 0)
    '                            PPSFontRay(i, 1) = HolderRay(i, 1)
    '                        Next
    '                    End If
    '                    PPSFontRay(PPSFontRay.getlength(0) - 1, 0) = New System.Drawing.Font(DirectCast(sender.TabPages(YY).Font.Name, String), makeit)
    '                    PPSFontRay(PPSFontRay.getlength(0) - 1, 1) = makeit
    '                    sender.TabPages(YY).Font = PPSFontRay(PPSFontRay.getlength(0) - 1, 0)
    '                End If
    '                'Catch ex As Exception
    '                'MsgBox("Error: Unable to change font size for " & sender.GetType.Name & ". " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly, "Select from Sysinfo")
    '                'End Try

    '                For zz = 0 To sender.TabPages(YY).Controls.Count - 1
    '                    'ResizeControl(sender.TabPages(y).Controls(z))
    '                    'Try
    '                    makeit = Myself.NestedFontSizes(NestedIndex(yy,zz,myself) * (Myself.ClientSize.Width / Myself.origWidth)
    '                    FoundFont = False
    '                    Try
    '                        i = (PPSFontRay.getlength(0))
    '                    Catch ex As Exception
    '                        ReDim PPSFontRay(0, 1)
    '                        PPSFontRay(0, 1) = 0
    '                    End Try
    '                    If PPSFontRay.getlength(0) > 0 Then
    '                        For i = 0 To PPSFontRay.getlength(0) - 1
    '                            If PPSFontRay(i, 1) = makeit Then
    '                                sender.TabPages(YY).Controls(zz).Font = PPSFontRay(i, 0)
    '                                FoundFont = True
    '                            End If
    '                        Next
    '                    End If
    '                    If FoundFont = False Then
    '                        If PPSFontRay(0, 1) > 0 Then
    '                            Dim HolderRay(PPSFontRay.getlength(0) - 1, PPSFontRay.getlength(1) - 1)
    '                            For i = 0 To PPSFontRay.getlength(0) - 1
    '                                HolderRay(i, 0) = PPSFontRay(i, 0)
    '                                HolderRay(i, 1) = PPSFontRay(i, 1)
    '                            Next
    '                            ReDim PPSFontRay(PPSFontRay.getlength(0), 1)
    '                            For i = 0 To HolderRay.GetLength(0) - 1
    '                                PPSFontRay(i, 0) = HolderRay(i, 0)
    '                                PPSFontRay(i, 1) = HolderRay(i, 1)
    '                            Next
    '                        End If
    '                        PPSFontRay(PPSFontRay.getlength(0) - 1, 0) = New System.Drawing.Font(DirectCast(sender.TabPages(YY).Controls(zz).Font.Name, String), makeit)
    '                        PPSFontRay(PPSFontRay.getlength(0) - 1, 1) = makeit
    '                        sender.TabPages(YY).Controls(zz).Font = PPSFontRay(PPSFontRay.getlength(0) - 1, 0)
    '                    End If
    '                    'Catch ex As Exception
    '                    'MsgBox("Error: Unable to change font size for " & sender.GetType.Name & ". " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly, "Select from Sysinfo")
    '                    'End Try

    '                    sender.TabPages(YY).Controls(zz).Height = sender.TabPages(YY).Controls(zz).Height * (Myself.ClientSize.Height / Myself.origHeight)
    '                    sender.TabPages(YY).Controls(zz).Top = sender.TabPages(YY).Controls(zz).Top * (Myself.ClientSize.Height / Myself.origHeight)
    '                    sender.TabPages(YY).Controls(zz).Width = sender.TabPages(YY).Controls(zz).Width * (Myself.ClientSize.Width / Myself.origWidth)
    '                    sender.TabPages(YY).Controls(zz).Left = sender.TabPages(YY).Controls(zz).Left * (Myself.ClientSize.Width / Myself.origWidth)
    '                Next
    '            Next
    '        Else
    '            Try
    '                makeit = Myself.ControlFontSizes(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '                FoundFont = False
    '                Try
    '                    i = (PPSFontRay.getlength(0))
    '                Catch ex As Exception
    '                    ReDim PPSFontRay(0, 1)
    '                    PPSFontRay(0, 1) = 0
    '                End Try
    '                If PPSFontRay.getlength(0) > 0 Then
    '                    For i = 0 To PPSFontRay.getlength(0) - 1
    '                        If PPSFontRay(i, 1) = makeit Then
    '                            sender.Font = PPSFontRay(i, 0)
    '                            FoundFont = True
    '                        End If
    '                    Next
    '                End If
    '                If FoundFont = False Then
    '                    If PPSFontRay(0, 1) > 0 Then
    '                        Dim HolderRay(PPSFontRay.getlength(0) - 1, PPSFontRay.getlength(1) - 1)
    '                        For i = 0 To PPSFontRay.getlength(0) - 1
    '                            HolderRay(i, 0) = PPSFontRay(i, 0)
    '                            HolderRay(i, 1) = PPSFontRay(i, 1)
    '                        Next
    '                        ReDim PPSFontRay(PPSFontRay.getlength(0), 1)
    '                        For i = 0 To HolderRay.GetLength(0) - 1
    '                            PPSFontRay(i, 0) = HolderRay(i, 0)
    '                            PPSFontRay(i, 1) = HolderRay(i, 1)
    '                        Next
    '                    End If
    '                    PPSFontRay(PPSFontRay.getlength(0) - 1, 0) = New System.Drawing.Font(DirectCast(sender.Font.Name, String), makeit)
    '                    PPSFontRay(PPSFontRay.getlength(0) - 1, 1) = makeit
    '                    sender.Font = PPSFontRay(PPSFontRay.getlength(0) - 1, 0)
    '                End If
    '            Catch ex As Exception
    '                MsgBox("Error: Unable to change font size for " & sender.GetType.Name & ". " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly, "Select from Sysinfo")
    '            End Try
    '            sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '            sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '            sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '            sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '        End If
    '    End If

    '    'If sender.GetType.Name = "PictureBox" Then
    '    '    sender.Height = Myself.Height
    '    '    sender.Width = Myself.Width
    '    'End If
    'End Sub
    Public Sub ResizeMe2(ByRef myself As Object)
        myself.visible = False
        If PPSMainForm.WindowState <> FormWindowState.Minimized Then
            BuildCtrlArray(myself)
            Dim ctrlContainer As Control
            Dim ctrlResized, ctrlFound As Boolean
            Dim Ctrl As Control
            Dim ratio As Double = (myself.ClientSize.Height / myself.origHeight)
            Dim num, z As Integer
            z = 0
            For Each ctrlContainer In myself.controls
                'Debug.Write("Level 0")
                'Debug.Write(ctrlContainer.Name)
                'Debug.Write(ctrlContainer.Handle.ToString.Trim)
                'Debug.Write(ratio.ToString)
                ctrlResized = False
                ctrlFound = False
                For num = 0 To CtrlIDarray.GetUpperBound(0)
                    'If CtrlIDarray(num, 0) = ctrlContainer.Handle.ToString.Trim Then
                    If CtrlIDarray(num).ctrl_handle = ctrlContainer.Handle Then
                        ctrlResized = CtrlIDarray(num).ctrl_resized
                        ctrlFound = True
                        Exit For
                    End If
                Next
                If ctrlFound And Not ctrlResized Then
                    With ctrlContainer
                        CtrlIDarray(num).ctrl_resized = True
                        .Height = .Height * ratio
                        .Top = .Top * ratio
                        .Width = .Width * ratio
                        .Left = .Left * ratio
                    End With
                    For Each Ctrl In ctrlContainer.Controls
                        'nestlevel = nestlevel + 1
                        'Debug.Write("Level " + nestlevel.ToString)
                        'Debug.Write(Ctrl.Name)
                        'Debug.Write(Ctrl.Handle.ToString.Trim)
                        'Debug.Write(ratio.ToString)
                        ResizeControl(Ctrl, ratio)
                    Next
                    'If Not ctrlContainer.Name.IndexOf("TabControl") > -1 Then
                    ResizeFont2(ctrlContainer, ratio)
                    'End If
                End If
                z = z + 1
            Next
        End If
        Try
            myself.visible = True
        Catch ex As Exception
            'gaff = true
        End Try
    End Sub
    Public Sub ResizeControl(ByRef Ctrl As Control, ByVal ratio As Double)
        Dim childCtrl As Control
        Dim i As Integer
        Dim ctrlResized, ctrlFound As Boolean
        ctrlResized = False
        ctrlFound = False
        With Ctrl
            For i = 0 To CtrlIDarray.GetUpperBound(0)
                'If .Handle.ToString.Trim = CtrlIDarray(i, 0) Then
                If .Handle = CtrlIDarray(i).ctrl_handle Then
                    ctrlFound = True
                    ctrlResized = CtrlIDarray(i).ctrl_resized
                    Exit For
                End If
            Next
            If ctrlFound And Not ctrlResized Then
                .Height = .Height * ratio
                .Top = .Top * ratio
                .Width = .Width * ratio
                .Left = .Left * ratio
                CtrlIDarray(i).ctrl_resized = True
                If Ctrl.HasChildren Then
                    For Each childCtrl In Ctrl.Controls
                        'nestlevel = nestlevel + 1
                        'Debug.Write("Level " + nestlevel.ToString)
                        'Debug.Write(Ctrl.Name)
                        'Debug.Write(Ctrl.Handle.ToString.Trim)
                        'Debug.Write(ratio.ToString)
                        ResizeControl(childCtrl, ratio)
                        'ResizeFont2(childCtrl, ratio)
                    Next
                End If
                ResizeFont2(Ctrl, ratio)
            End If
        End With
        'ResizeFont(Ctrl, myself, -9, -9, z)
        'ResizeMe2(Ctrl, myself, z)

    End Sub
    Private Sub BuildCtrlArray(ByRef myself As Object)
        ' Add top level controls to the array
        ReDim CtrlIDarray(myself.controls.count - 1) ', 1)
        Dim ctrlContainer, ctrl As Control
        Dim num As Integer = 0
        Dim z As Integer
        For Each ctrlContainer In myself.controls
            For num = 0 To CtrlIDarray.GetUpperBound(0)
                If CtrlIDarray(num).ctrl_handle = 0 Then
                    Exit For
                End If
            Next
            'CtrlIDarray(num, 0) = ctrlContainer.Handle.ToString.Trim
            Try
                CtrlIDarray(num).ctrl_handle = ctrlContainer.Handle '.ToString.Trim
            Catch ex As Exception
                'no action taken
            End Try
            CtrlIDarray(num).ctrl_name = ctrlContainer.Name
            CtrlIDarray(num).ctrl_resized = False
            ' Add Child controls of top level controls to the array
            If ctrlContainer.HasChildren Then
                Dim i As Integer
                'Dim tmpCtrlArray(CtrlIDarray.GetUpperBound(0), 1)
                'For i = 0 To CtrlIDarray.GetUpperBound(0)
                '    tmpCtrlArray(i, 0) = CtrlIDarray(i, 0)
                '    tmpCtrlArray(i, 1) = CtrlIDarray(i, 1)
                'Next
                ReDim Preserve CtrlIDarray(CtrlIDarray.GetUpperBound(0) + ctrlContainer.Controls.Count) ', 1)
                'For i = 0 To tmpCtrlArray.GetUpperBound(0)
                '    CtrlIDarray(i, 0) = tmpCtrlArray(i, 0)
                '    CtrlIDarray(i, 1) = tmpCtrlArray(i, 1)
                'Next
                For i = 0 To CtrlIDarray.GetUpperBound(0)
                    If CtrlIDarray(i).ctrl_handle = 0 Then
                        Exit For
                    End If
                Next
                For Each ctrl In ctrlContainer.Controls
                    Try
                        CtrlIDarray(i).ctrl_handle = ctrl.Handle '.ToString.Trim
                        CtrlIDarray(i).ctrl_name = ctrl.Name
                        CtrlIDarray(i).ctrl_resized = False
                        i = i + 1
                    Catch ex As Exception
                        'no action taken
                    End Try
                Next
                For Each ctrl In ctrlContainer.Controls
                    AddChildCtrlsToArray(ctrl)
                Next
            End If
        Next

    End Sub
    Private Sub AddChildCtrlsToArray(ByRef Ctrl As Control)
        Dim childCtrl As Control
        Dim i As Integer
        Dim ctrlResized, ctrlFound As Boolean
        ctrlResized = False
        ctrlFound = False
        For i = 0 To CtrlIDarray.GetUpperBound(0)
            If CtrlIDarray(i).ctrl_handle = 0 Then
                Exit For
            Else
                'If Ctrl.Handle.ToString.Trim = CtrlIDarray(i, 0) Then
                If Ctrl.Handle = CtrlIDarray(i).ctrl_handle Then
                    ctrlFound = True
                    Exit For
                End If
            End If
        Next
        If Not ctrlFound Then
            Try
                CtrlIDarray(i).ctrl_handle = Ctrl.Handle '.ToString.Trim
                CtrlIDarray(i).ctrl_name = Ctrl.Name
                CtrlIDarray(i).ctrl_resized = False
            Catch ex As Exception
                'no action taken
            End Try
        End If
        If Ctrl.HasChildren Then
            Dim k As Integer
            'Dim tmpCtrlArray(CtrlIDarray.GetUpperBound(0), 1)
            'For k = 0 To CtrlIDarray.GetUpperBound(0)
            '    tmpCtrlArray(k, 0) = CtrlIDarray(k, 0)
            '    tmpCtrlArray(k, 1) = CtrlIDarray(k, 1)
            'Next
            ReDim Preserve CtrlIDarray(CtrlIDarray.GetUpperBound(0) + Ctrl.Controls.Count) ', 1)
            'For k = 0 To tmpCtrlArray.GetUpperBound(0)
            '    CtrlIDarray(k, 0) = tmpCtrlArray(k, 0)
            '    CtrlIDarray(k, 1) = tmpCtrlArray(k, 1)
            'Next
            For Each childCtrl In Ctrl.Controls
                AddChildCtrlsToArray(childCtrl)
            Next
        End If
    End Sub
    Public Sub ResizeFont2(ByRef thisCtrl As Control, ByVal NewRatio As Double)
        Dim makeit As Single
        Dim makeitrow As Integer
        Dim FoundFont, UnderLineBool, ItalicBool As Boolean
        Dim i As Integer
        UnderLineBool = False
        ItalicBool = False
        Try
            makeit = thisCtrl.Font.Size * NewRatio  '  PPSForm.ControlFontSizes(Controlnum) * (PPSForm.ClientSize.Width / PPSForm.origWidth)
            FoundFont = False
            Try
                i = (PPSFontRay.getlength(0))
            Catch ex As Exception
                ReDim PPSFontRay(0, 3)
                PPSFontRay(0, 1) = 0
            End Try
            If PPSFontRay.getlength(0) > 0 Then
                For i = 0 To PPSFontRay.getlength(0) - 1
                    If PPSFontRay(i, 1) = makeit And PPSFontRay(i, 2) = thisCtrl.Font.Underline _
                                                 And PPSFontRay(i, 3) = thisCtrl.Font.Italic Then
                        thisCtrl.Font = PPSFontRay(i, 0)
                        FoundFont = True
                    End If
                Next
            End If
            If FoundFont = False Then
                If PPSFontRay(0, 1) > 0 Then
                    Dim HolderRay(PPSFontRay.getlength(0) - 1, PPSFontRay.getlength(1) - 1)
                    For i = 0 To PPSFontRay.getlength(0) - 1
                        HolderRay(i, 0) = PPSFontRay(i, 0)
                        HolderRay(i, 1) = PPSFontRay(i, 1)
                        HolderRay(i, 2) = PPSFontRay(i, 2)
                        HolderRay(i, 3) = PPSFontRay(i, 3)
                    Next
                    ReDim PPSFontRay(PPSFontRay.getlength(0), 3)
                    For i = 0 To HolderRay.GetLength(0) - 1
                        PPSFontRay(i, 0) = HolderRay(i, 0)
                        PPSFontRay(i, 1) = HolderRay(i, 1)
                        PPSFontRay(i, 2) = HolderRay(i, 2)
                        PPSFontRay(i, 3) = HolderRay(i, 3)
                    Next
                End If
                '                PPSFontRay(PPSFontRay.getlength(0) - 1, 0) = New System.Drawing.Font(DirectCast(thisCtrl.Font.Name, String), makeit)
                PPSFontRay(PPSFontRay.getlength(0) - 1, 0) = New System.Drawing.Font(DirectCast(thisCtrl.Font.Name, String), makeit, thisCtrl.Font.Style)
                PPSFontRay(PPSFontRay.getlength(0) - 1, 1) = makeit
                PPSFontRay(PPSFontRay.getlength(0) - 1, 2) = thisCtrl.Font.Underline
                PPSFontRay(PPSFontRay.getlength(0) - 1, 3) = thisCtrl.Font.Italic
                thisCtrl.Font = PPSFontRay(PPSFontRay.getlength(0) - 1, 0)
            End If
        Catch ex As Exception
            'MsgBox("Error: Unable to change font size for " & sender.GetType.Name & ". " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly, "Select from Sysinfo")
        End Try

    End Sub
    '''Public Sub ResizeMe(ByRef sender As Object, ByVal Myself As Object, ByVal z As Integer)
    '''    If PPSMainForm.WindowState <> FormWindowState.Minimized Then

    '''        If sender.GetType.Name = "PictureBox" Then
    '''            sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '''            sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '''            sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '''            sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '''        ElseIf sender.GetType.Name = "TabControl" Then
    '''            sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '''            sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '''            sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '''            sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '''            Dim YY, zz As Integer
    '''            For YY = 0 To sender.TabPages.Count - 1
    '''                With sender.TabPages(YY)
    '''                    .Height = .Height * (Myself.ClientSize.Height / Myself.origHeight)
    '''                    .Top = .Top * (Myself.ClientSize.Height / Myself.origHeight)
    '''                    .Width = .Width * (Myself.ClientSize.Width / Myself.origWidth)
    '''                    .Left = .Left * (Myself.ClientSize.Width / Myself.origWidth)
    '''                End With
    '''                ResizeFont(sender, Myself, -9, -9, z)
    '''                'ResizeFont2(sender, (Myself.ClientSize.Width / Myself.origWidth))
    '''                For zz = 0 To sender.TabPages(YY).Controls.Count - 1
    '''                    'ResizeControl(sender.TabPages(y).Controls(z))
    '''                    ResizeFont(sender.tabpages(YY).controls(zz), Myself, YY, zz, z)
    '''                    'ResizeFont2(sender.tabpages(YY).controls(zz), (Myself.ClientSize.Width / Myself.origWidth))
    '''                    With sender.TabPages(YY).controls(zz)
    '''                        .Height = .Height * (Myself.ClientSize.Height / Myself.origHeight)
    '''                        .Top = .Top * (Myself.ClientSize.Height / Myself.origHeight)
    '''                        .Width = .Width * (Myself.ClientSize.Width / Myself.origWidth)
    '''                        .Left = .Left * (Myself.ClientSize.Width / Myself.origWidth)
    '''                    End With
    '''                Next
    '''            Next
    '''        Else
    '''            ResizeFont(sender, Myself, -9, -9, z)
    '''            'ResizeFont2(sender, (Myself.ClientSize.Width / Myself.origWidth))
    '''            sender.Height = Myself.ControlHeights(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '''            sender.Top = Myself.ControlTops(z) * (Myself.ClientSize.Height / Myself.origHeight)
    '''            sender.Width = Myself.ControlWidths(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '''            sender.Left = Myself.ControlLefts(z) * (Myself.ClientSize.Width / Myself.origWidth)
    '''        End If
    '''    End If

    '''    'If sender.GetType.Name = "PictureBox" Then
    '''    '    sender.Height = Myself.Height
    '''    '    sender.Width = Myself.Width
    '''    'End If
    '''End Sub
    Public Sub ResizeFont(ByRef ThisControl As Object, ByRef PPSForm As Object, ByVal yy As Integer, ByVal zz As Integer, ByVal Controlnum As Integer)
        'Public Sub ResizeFont(ByRef ThisControl As Control, ByRef PPSForm As Object, ByVal yy As Integer, ByVal zz As Integer, ByVal Controlnum As Integer)
        Dim makeit As Single
        Dim makeitrow As Integer
        Dim FoundFont As Boolean
        Dim i As Integer
        Try
            If yy >= 0 And zz >= 0 Then
                makeitrow = NestedIndex(yy, zz, PPSForm)
                'makeit = PPSForm.NestedFontSizes(makeitrow * (PPSForm.ClientSize.Width / PPSForm.origWidth))
                makeit = PPSForm.NestedControlFontSizes(makeitrow) * (PPSForm.ClientSize.Width / PPSForm.origWidth)
            Else
                makeit = PPSForm.ControlFontSizes(Controlnum) * (PPSForm.ClientSize.Width / PPSForm.origWidth)
            End If
            FoundFont = False
            Try
                i = (PPSFontRay.getlength(0))
            Catch ex As Exception
                ReDim PPSFontRay(0, 2)
                PPSFontRay(0, 1) = 0
            End Try
            If PPSFontRay.getlength(0) > 0 Then
                For i = 0 To PPSFontRay.getlength(0) - 1
                    If PPSFontRay(i, 1) = makeit And PPSFontRay(i, 2) = ThisControl.Font.Underline Then
                        ThisControl.Font = PPSFontRay(i, 0)
                        FoundFont = True
                    End If
                Next
            End If
            If FoundFont = False Then
                If PPSFontRay(0, 1) > 0 Then
                    Dim HolderRay(PPSFontRay.getlength(0) - 1, PPSFontRay.getlength(1) - 1)
                    For i = 0 To PPSFontRay.getlength(0) - 1
                        HolderRay(i, 0) = PPSFontRay(i, 0)
                        HolderRay(i, 1) = PPSFontRay(i, 1)
                        HolderRay(i, 2) = PPSFontRay(i, 2)
                    Next
                    ReDim PPSFontRay(PPSFontRay.getlength(0), 1)
                    For i = 0 To HolderRay.GetLength(0) - 1
                        PPSFontRay(i, 0) = HolderRay(i, 0)
                        PPSFontRay(i, 1) = HolderRay(i, 1)
                        PPSFontRay(i, 2) = HolderRay(i, 2)
                    Next
                End If
                PPSFontRay(PPSFontRay.getlength(0) - 1, 0) = New System.Drawing.Font(DirectCast(ThisControl.Font.Name, String), makeit)
                PPSFontRay(PPSFontRay.getlength(0) - 1, 1) = makeit
                PPSFontRay(PPSFontRay.getlength(0) - 1, 2) = False
                ThisControl.Font = PPSFontRay(PPSFontRay.getlength(0) - 1, 0)
            End If
        Catch ex As Exception
            'MsgBox("Error: Unable to change font size for " & sender.GetType.Name & ". " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly, "Select from Sysinfo")
        End Try

    End Sub
    Public Function NestedIndex(ByVal PanelNo As Integer, ByVal ControlNo As Integer, ByVal PPSForm As Object) As Integer
        Dim retval As Integer
        Dim i As Integer
        For i = 0 To PPSForm.NestedControlCount - 1
            If PanelNo = PPSForm.NestedControlPanelNumber(i) And ControlNo = PPSForm.NestedControlControlNumber(i) Then
                retval = i
                Exit For
            End If
        Next
        Return (retval)
    End Function

    'Public Sub ResizeMe(ByVal myself As Object, ByVal sender As Object)
    '    Dim zz, yy As Integer
    '    If myself.origHeight <= 0 Then
    '        MsgBox("Busted")
    '    End If
    '    sender.Height = sender.Height * (myself.ClientSize.Height / myself.origHeight)
    '    sender.Top = sender.Top * (myself.ClientSize.Height / myself.origHeight)
    '    sender.Width = sender.Width * (myself.ClientSize.Width / myself.origWidth)
    '    sender.Left = sender.Left * (myself.ClientSize.Width / myself.origWidth)
    '    'sender.Font.Size = sender.Font.Size * (Myself.ClientSize.Width / Myself.origWidth)
    '    If sender.GetType.Name = "TabControl" Then
    '        For yy = 0 To sender.TabPages.Count - 1
    '            sender.TabPages(yy).Height = sender.TabPages(yy).Height * (myself.ClientSize.Height / myself.origHeight)
    '            sender.TabPages(yy).Top = sender.TabPages(yy).Top * (myself.ClientSize.Height / myself.origHeight)
    '            sender.TabPages(yy).Width = sender.TabPages(yy).Width * (myself.ClientSize.Width / myself.origWidth)
    '            sender.TabPages(yy).Left = sender.TabPages(yy).Left * (myself.ClientSize.Width / myself.origWidth)
    '            For zz = 0 To sender.TabPages(yy).Controls.Count - 1
    '                'ResizeControl(sender.TabPages(y).Controls(z))
    '                sender.TabPages(yy).Controls(zz).Font.Size = sender.TabPages(yy).Controls(zz).Font.Size * (myself.ClientSize.Width / myself.origWidth)
    '                sender.TabPages(yy).Controls(zz).Height = sender.TabPages(yy).Controls(zz).Height * (myself.ClientSize.Height / myself.origHeight)
    '                sender.TabPages(yy).Controls(zz).Top = sender.TabPages(yy).Controls(zz).Top * (myself.ClientSize.Height / myself.origHeight)
    '                sender.TabPages(yy).Controls(zz).Width = sender.TabPages(yy).Controls(zz).Width * (myself.ClientSize.Width / myself.origWidth)
    '                sender.TabPages(yy).Controls(zz).Left = sender.TabPages(yy).Controls(zz).Left * (myself.ClientSize.Width / myself.origWidth)
    '            Next
    '        Next
    '    End If
    'End Sub
    Public Function mkplural(ByVal stupid As String) As String
        '        function mkplural
        '        parameters(stupid)
        Dim retval, lastlet, nextlast As String
        'lastlet = Right(Trim(stupid), 1)
        lastlet = stupid.ToString.Trim.Substring(stupid.ToString.Trim.Length - 1, 1)
        'nextlast = substr(stupid, Len(Trim(stupid)) - 1, 1)
        nextlast = stupid.ToString.Trim.Substring(stupid.ToString.Trim.Length - 2, 1)
        Select Case lastlet
            Case "y"
                Select Case nextlast
                    Case "a", "e", "i", "o", "u"
                        retval = stupid.ToString.Trim & "s"
                    Case Else
                        retval = stupid.ToString.Trim.Substring(1, stupid.ToString.Trim.Length - 1) & "ies"
                End Select
            Case "s"
                retval = stupid.ToString.Trim & "es"
            Case Else
                retval = stupid.ToString.Trim & "s"
        End Select
        Return retval

    End Function

    Public Function firstday(ByVal fromdate As Date, ByVal manymonths As Integer) As Date
        '        parameters(fromdate, manymonths)
        If manymonths = 0 Then
            firstday = DateSerial(Year(fromdate), Month(fromdate), 1)
        End If
        If manymonths <> 0 Then
            fromdate = DateAdd(DateInterval.Month, manymonths, fromdate)
            firstday = DateSerial(Year(fromdate), Month(fromdate), 1)
        End If
        'fday = fromdate - Day(fromdate)
        'do case
        '   case manymonths=0
        '           fday = fday + 1
        '   case manymonths>0
        '       Do While manymonths > 0
        '           fday = fday + 36 - day(fday + 35)
        '           manymonths = manymonths - 1
        '       enddo()
        '   case manymonths<0
        '       Do While manymonths < 0
        '           fday = fday - day(fday - 1)
        '           manymonths = manymonths + 1
        '       enddo()
        '   endcase()
    End Function
    Public Function goodeffdate(ByVal moo As WeakReference, ByVal waz As WeakReference) As WeakReference
        '        parameters(moo, waz)
        '        iz = varread()
        'if (''<>alltrim(dtoc(&iz,1)) and &iz>lasteff and &iz>=clients.admitted and (&iz<=clients.admitted+30 or &iz<=max(lasteff,clients.admitted)+366 or dtoc(lasteff)='  '))
        '  ret=True
        '        Else
        '            timedmessage("Date must be between " + dtoc(max(lasteff, clients.admitted)) + " and " + dtoc(max(clients.admitted + 30, max(lasteff, clients.admitted) + 366)))
        '   &iz = &waz
        '            ret = 0
        '        End If
        '        Return ret
    End Function

    Public Function goodmeetdate(ByVal lowrange As WeakReference, ByVal hirange As WeakReference, ByVal blankok As WeakReference, ByVal message As WeakReference, ByVal waz As WeakReference) As WeakReference
        '        parameters(lowrange, hirange, blankok, mesage, waz)
        '        iz = varread()
        'if (&iz<lowrange and &iz <> {}) or &iz>hirange or (&iz = {} and not blankok)
        '            timedmessage(mesage)
        '  &iz = &waz
        '            ret = 0
        '        Else
        '  ret=True
        '        End If
        '        Return ret
    End Function
    Public Function bracket(ByVal t As Integer, ByVal l As Integer, ByVal len As Integer, ByVal mess As String) As Boolean
        '        parameters(t, l, len, mess)
        '@ t+.5,l TO t+.5,l+len ;
        '        PEN(1, 8)
        '@ t,l TO t+.5,l ;
        '        PEN(1, 8)
        '@ t,l+len TO t+.5,l+len ;
        '        PEN(1, 8)
        '        ctrpad = (len - (txtwidth(mess, "Arial", 10) * 7 / 10)) / 2
        '@ t,l+ctrpad say mess font "Arial",7
        'return True
        Return True
    End Function
    Public Function winsay(ByVal row As Integer, ByVal txt As String, ByVal fnt As String, ByVal psize As Integer, ByVal style As String) As Boolean
        '        parameters(row, txt, fnt, psize, style)
        '        Private sc, ec, cs, paramcount
        '        paramcount = parameters()
        '@ row,0 say ""
        '        sc = col()
        '        If paramcount > 4 Then
        '  @ row,0 say txt font fnt, psize style style color RGB(255,255,255,255,255,255)
        '        Else
        '            If paramcount > 2 Then
        '    @ row,0 say txt font fnt, psize color RGB(255,255,255,255,255,255)
        '            Else
        '    @ row,0 say txt color RGB(255,255,255,255,255,255)
        '            End If
        '        End If
        '        ec = col()
        '@ row,0
        '        cs = (wcols() - (ec - sc)) / 2
        '        If paramcount > 2 Then
        '  @ row,cs say txt font fnt, psize
        '        Else
        '  @ row,cs say txt
        '        End If
        'return True
        Return True
    End Function
    'function dawdle2
    '        parameters(t, l, b, r, msg)
    '        Private optray, numopts, diasave, retval, maxlen, indent, spoint, rackwide, numbut, z, toplen
    '        retval = 1
    '        If wexist("ppsmain") Then
    '            ppsCurWin = "ppsmain"
    '        Else
    '            ppsCurWin = "screen"
    '        End If
    'define window dawdle2 in wind &ppsCurWin ;
    '  at t*.75,l*1.3375 ;
    '  size (b-t)*.75,(r-l)*1.3375 ;
    '  NOCLOSE ;
    '  NOFLOAT ;
    '  NOGROW ;
    '  NOMINIMIzE ;
    '  NOzOOM ;
    '  panel  ;
    '  font defafont, defasize ;
    '        style("B")
    'activate window dawdle2
    '        If len(msg) < 256 Then
    '  set readborder off
    '  if wrows() > 4 and wcols() > 4
    '    @ .75,2 say msg size wrows()-4, wcols()-4
    '            Else
    '    @ .75,2 say msg
    '            End If
    '  set readborder on
    '        Else
    '  set readborder off
    '  if wrows() > 4 and wcols() > 4
    '    @ .75,2 edit msg size wrows()-4, wcols()-4 disable color (decolor)
    '            Else
    '    @ .75,2 edit msg size wrows(), wcols() disable color (decolor)
    '            End If
    '  set readborder on
    '        End If
    '*!*	if len(msg)>wcols()*.9
    '*!*	  mw=set("MEMOWIDTH")
    '*!*	  set memowidth to r-(l+5)
    '*!*	  lin=memline(msg)
    '*!*	  for z=1 to lin
    '*!*	    @ z-.25,2 say mline(msg,z) font defafont,defasize
    '*!*	  next
    '*!*	  set memowidth to mw
    '*!*	  *@ .75,2 edit msg function "I" size wrows()-4, wcols()-4 disable color ,,RGB(255,255,255,255,255,255),,,,,,,RGB(0,0,0,255,255,255) font defafont,defasize
    '*!*	else
    '*!*	  wc=winsay(.75,msg)
    '*!*	endif
    '        Return retval

    'function dawdle
    '        parameters(msg)
    '        Private optray, numopts, diasave, retval, maxlen, indent
    'wait wind msg nowait
    '        Return ""

    'function attimes
    'parameters find,in
    '        Private bt, tp, nu
    '        tp = 1
    '        bt = 0
    'do while at(find,in,tp)>0
    '            bt = tp
    '            tp = tp + 4
    '            enddo()
    '            Do While tp - bt > 1
    '                nu = bt + (int(tp - bt) / 2)
    '  if at(find,in,nu)>0
    '                    bt = nu
    '                Else
    '                    tp = nu
    '                End If
    '                enddo()
    '                Return bt

    'function achoice
    '        parameters(t, l, s, r, ray)
    '        Private ret
    '        ret = 0
    '@ t,l get ret from ray
    '        READ()
    '        Return ret

    'function memoedit
    '        parameters(msg, t, l, b, r, wc1, wc2, wc3, wc4)
    '@ t,l edit msg size b+1-t,r+1-l color ,&invcolor,,,&invcolor,,&invcolor
    '        READ()
    '        Return msg

    'function ducat
    '        Private retval
    'do case
    'case dtoc(servobj->completed)<>"  "
    '            retval = 1
    'case target<date()
    '            retval = 2
    'case startdate<=date()
    '            retval = 3
    '            otherwise()
    '            retval = 4
    '            endcase()
    '            Return retval

    'function cyc
    '*save scree to cycs
    '@ 11,15+lstart get mcpick from daymon
    '        READ()
    '*rest scree from cycs
    '@ 11,15+lstart say daymon(mcpick]
    'set cursor on
    'return True

    'function randnum
    '        parameters(fromoneto)
    '        Private retval
    '        retval = 0
    'do while retval<1 or retval>fromoneto
    '            randseed = randseed * 997
    '            randseed = randseed - int(randseed)
    '            retval = 1 + int(fromoneto * randseed)
    '            enddo()
    '            Return retval

    'function blankrec
    '        Private z, bfn, bft, rmac
    '        wc = afields(bfn)
    '        For z = 1 To fcount()
    '  rmac=bfn(z,1]
    '  do case
    '  case bfn(z,2]$"CM"
    '    replace &rmac with ""
    '  case bfn(z,2]="L"
    '    replace &rmac with False
    '  case bfn(z,2]="D"
    '    replace &rmac with {}
    '  case bfn(z,2]="N"
    '    replace &rmac with 0
    '                endcase()
    'next
    'return (True)

    'function dirplace
    '        parameters(whatdir)
    '        Private ontheway, savedir
    'if right(whatdir,1)='\'
    '            whatdir = subs(whatdir, 1, len(whatdir) - 1)
    '        End If
    '        savedir = whatdir
    'ontheway=''
    'do while ''<>trim(whatdir)
    '  ontheway=ontheway+subs(whatdir,1, iif(at('\',subs(whatdir,2))>0 , at('\',subs(whatdir,2)),len(whatdir)) )
    '  whatdir=subs(whatdir, iif(at('\',subs(whatdir,2))>0 , at('\',subs(whatdir,2)),len(whatdir))+1 )
    '            mkdir(ontheway)
    '            enddo()
    '            mkdir(savedir)
    'return (isdir(savedir) or ':\'=subs(savedir,2) or '\'=savedir)

    'function isdir
    '        parameters(sd)
    '        Private diray, ret, ct
    'if trim(substr(sd,2))==":\" or trim(substr(sd,2))==":"
    '            ret = isdrive(substr(sd, 1, 1)) = 2
    '        Else
    '            ct = adir(diray, sd, "D")
    '            If ct > 0 Then
    '    ret="D"$upper(diray(1,5])
    '            Else
    '    ret=False
    '            End If
    '        End If
    '        Return ret

    'function raysum
    'parameters ray,sta,end
    '        Private retval, tval, z
    'tval=ray(sta]
    '        If type("tval") = "C" Then
    '  retval=''
    '        Else
    '            retval = 0
    '        End If
    'for z=sta to end
    '  retval=retval+ray(z]
    '        Next
    '        Return (retval)

    Public Function decrypt(ByRef cryptme As String, ByRef mask As String) As String
        'parameters(cryptme, mask)
        Dim ret As String
        If cryptme.Length < 3 Then
            ret = cryptme
        Else
            ret = trcrypt(cryptme, mask)
        End If
        Return ret
    End Function

    'function encrypt
    '        parameters(cryptme, mask)
    '        Private ret
    '        If len(cryptme) < 3 Then
    '            ret = cryptme
    '        Else
    '            ret = trcrypt(cryptme, mask)
    '        End If
    '        Return ret

    Public Function trcrypt(ByRef cryptme As String, ByRef mask As String) As String
        'parameters(cryptme, mask)
        Dim i, j, len, pwlen, passnum, passnuma, buff, ret, wkc As Integer
        len = cryptme.Length
        pwlen = mask.Length
        passnum = Int((((Int(Int(pasword(mask)) / 997) - 1) Mod 254) + 1))
        i = 0
        j = 0
        ret = ""
        Do While i < len
            passnuma = ((passnum + (i - len)) - 1)
            If passnuma > 0 Then
                passnuma = passnuma Mod 254
            Else
                passnuma = -(-passnuma Mod 254)
            End If
            passnum = Int(passnuma + 1)
            'wkc = ppsxor(Asc(subs(cryptme, i + 1, 1)), ppsxor((passnum + 0), Asc(subs(mask, j + 1, 1))))
            wkc = (Asc(cryptme.Substring(i + 1, 1))) Xor ((passnum + 0) Xor Asc(mask.Substring(j + 1, 1)))
            ret = ret + IIf(wkc = 0, cryptme.Substring(i + 1, 1), Chr(wkc))
            i = i + 1
        Loop
        Return ret
    End Function

    Public Function pasword(ByRef sttr As String) As Integer
        'parameters(sttr)
        Dim z, ret, pw_min_num As Integer
        pw_min_num = 10000000
        If sttr.Length > 2 Then
            ret = 1
            For z = 0 To sttr.Length - 1
                ret = ret + Asc(sttr.Substring(z, 1)) + z - 1 'Asc(subs(sttr, z)) + z - 1
            Next
            Do While ret < pw_min_num
                ret = ret * 2
            Loop
        Else
            ret = -1
        End If
        Return ret
    End Function
    'function xor
    '        parameters(m1, m2)
    '        Private z, ret, num1, num2
    '        num1 = m1
    '        num2 = m2
    '        If num1 < 0 Then
    '            num1 = 65536 + num1
    '        End If
    '        If num2 < 0 Then
    '            num2 = 65536 + num2
    '        End If
    '        ret = 0
    '        For z = 1 To 8
    '  if mod(num1,2)<>mod(num2,2)
    '    ret=ret+2**(z-1)
    '            End If
    '            num1 = int(num1 / 2)
    '            num2 = int(num2 / 2)
    '        Next
    '        Return ret

    'function ascii2array
    '        parameters(varnam, array_name, maxwide)
    '        Private tmp
    'set memowidth to maxwide
    '        _MLINE = 0
    '        tmp = memlines(varnam)
    '        For z = 1 To tmp
    '  &array_name(z]=mline(varnam,1,_MLINE)
    '        Next
    '        Return tmp

    'function softstrip
    '        parameters(stripthis)
    'do while at(' '+chr(141)+chr(10),stripthis)>0
    '  stripthis=stuff(stripthis,at(' '+chr(141)+chr(10),stripthis)+1,2,'')
    '            enddo()
    'do while at(chr(141)+chr(10)+' ',stripthis)>0
    '  stripthis=stuff(stripthis,at(chr(141)+chr(10)+' ',stripthis),2,'')
    '                enddo()
    '                Do While at(chr(141) + chr(10), stripthis) > 0
    '  stripthis=stuff(stripthis,at(chr(141)+chr(10),stripthis),2,' ')
    '                    enddo()
    '                    Return (stripthis)

    'function wkarea
    '        parameters(als)
    '        Private z, ret
    'local frick(1]
    '        aused(frick)
    'set exact on
    '        fridex = ascan(frick, upper(trim(als)))
    'set exact off
    '        If fridex > 0 Then
    '  ret=frick(fridex+1]
    '        Else
    '            ret = 0
    '        End If
    '        Return ret

    'function msctr
    'parameters string,width
    '        local(ret)
    'if len(string)>=width
    '  ret = subs(string,1,width)
    '        Else
    '  ret = space((width-len(string))/2)+string
    '        End If
    '        Return ret

    'function ljust
    'parameters string
    'return (string+(space(len(string)-len(ltrim(string)))))

    Public Function atword(ByVal word As String, ByVal sentence As String) As String
        '        parameters(word, sentence)
        '        Private z, retval, atemp, apre, apost
        Dim z, atemp As Integer
        Dim retval, apre, apost As String
        Dim mojo As Boolean
        mojo = True
        retval = 0
        z = 1
        Do While mojo
            atemp = atnum(word, sentence, z)
            If atemp = 0 Then
                Exit Function
            End If
            If atemp > 1 Then
                apre = sentence.Substring(atemp - 1, 1)
            Else
                apre = "*"
            End If
            apost = sentence.Substring(atemp + Len(word), 1)
            If "" = apost Then
                apost = "*"
            End If
            '   If Not (isalpha(apre) Or isalpha(apost)) Then
            '   retval = atemp
            '   Exit Function
            '   End If
            z = z + 1
        Loop
        Return retval
    End Function

    Public Function atnum(ByVal c As String, ByVal s As String, ByVal n As Integer) As Integer
        '        parameters(c, s, n)
        '        Private needle, tmp, retval, z1
        Dim needle, tmp, retval, z1 As Integer
        needle = 1
        For z1 = 1 To n
            '    tmp=s.
            '    tmp = at(c, subs(s, needle))
            needle = needle + tmp
            retval = needle - 1
            If tmp = 0 Then
                retval = 0
                Exit Function
            Else
                retval = needle - 1
            End If
        Next
        Return retval

        '*old atword
        '*do case
        '*case sentence=word+' '
        '*  return (1)
        '*case at(' '+word+' ',sentence)>0
        '*  return (at(' '+word+' ',sentence)+1)
        '*case at(' '+word+',',sentence)>0
        '*  return (at(' '+word+',',sentence)+1)
        '*case at(' '+word+')',sentence)>0
        '*  return (at(' '+word+')',sentence)+1)
        '*case at(' '+word+'.',sentence)>0
        '*  return (at(' '+word+'.',sentence)+1)
        '*case at(' '+word+';',sentence)>0
        '*  return (at(' '+word+';',sentence)+1)
        '*case at(' '+word+':',sentence)>0
        '*  return (at(' '+word+':',sentence)+1)
        '*case at('('+word+' ',sentence)>0
        '*  return (at('('+word+' ',sentence)+1)
        '*case at(chr(10)+word+' ',sentence)>0
        '*  return (at(chr(10)+word+' ',sentence)+1)
        '*case at(chr(9)+word+' ',sentence)>0
        '*  return (at(chr(9)+word+' ',sentence)+1)
        '*case tailmatch(' '+word,sentence)
        '*  return (at(' '+word,sentence)+1)
        '*otherwise
        '*  return (0)
        '*endcase
    End Function
    Public Function ConvertType(ByVal intype As String) As System.Data.Odbc.OdbcType
        Dim retval As System.Data.Odbc.OdbcType
        If intype = "String" Then
            retval = System.Data.Odbc.OdbcType.Char
        ElseIf intype = "DateTime" Then
            retval = System.Data.Odbc.OdbcType.DateTime
        ElseIf intype = "Boolean" Then
            retval = System.Data.Odbc.OdbcType.Bit
        ElseIf intype = "Integer" Or intype = "Int32" Then
            retval = System.Data.Odbc.OdbcType.Int
        ElseIf intype = "Double" Or intype = "Float" Then
            retval = System.Data.Odbc.OdbcType.Double
        ElseIf intype = "Image" Then
            retval = System.Data.Odbc.OdbcType.Image
        ElseIf intype = "Text" Then
            retval = System.Data.Odbc.OdbcType.Text
        End If
        Return (retval)
    End Function
    Public Sub NohiBits(ByRef instring As String, ByVal instringlen As Integer)
        '        int nohibits(unsigned char * mst, int cln)
        '       {
        '       	int z;
        '       	for (z=0;z<cln;z++) {
        '		        if (mst[z]>127) mst[z] = mst[z] & (char) 127;
        '		        if ( (mst[z]<32) && (mst[z]!=13) && (mst[z]!=10) ) mst[z] = (char) 32;
        '	        };
        '	        return -1;
        '       }
        Dim z As Integer
        For z = 0 To instringlen - 1
            If instring.Chars(z) < Chr(32) Or instring.Chars(z) > Chr(127) Then
                instring.Replace(instring.Chars(z), " ")
            End If
        Next
    End Sub
    'function casematch
    '        parameters(outword, inword)
    '        If inword = "<" Then
    '            inword = subs(inword, 2)
    '        End If
    'do case
    'case lower(inword)=inword
    '            Return (lower(outword))
    'case upper(inword)=inword
    '            Return (upper(outword))
    'case upper(subs(inword,1,1))+lower(subs(inword,2))=inword
    '            Return (upper(subs(outword, 1, 1)) + lower(subs(outword, 2)))
    '            endcase()
    Public Function permitted(ByVal TableName As String, ByVal RightsType As String) As Boolean
        'Return True
        Dim retval As Boolean
        If UserIsSysAdmin And Not "sa" = odbcusername.Trim.ToLower Then
            retval = True
        Else
            If TableName.Trim.ToUpper = "KEYSERVR" Then
                retval = True
            Else
                Dim I As Integer
                retval = False
                For I = 1 To tabledex
                    If TableName.Trim.ToUpper = TableInfo(I).TableName Then
                        If RightsType.Trim.ToUpper.IndexOf("SELECT") >= 0 Then 'If "SELECT" = RightsType.Trim.ToUpper Then
                            retval = TableInfo(I).CanSelect
                        End If
                        If RightsType.Trim.ToUpper.IndexOf("INSERT") >= 0 Then '"INSERT" = RightsType.Trim.ToUpper Then
                            retval = TableInfo(I).CanInsert
                        End If
                        If RightsType.Trim.ToUpper.IndexOf("UPDATE") >= 0 Then '"UPDATE" = RightsType.Trim.ToUpper Then
                            retval = TableInfo(I).CanUpdate
                        End If
                        If RightsType.Trim.ToUpper.IndexOf("DELETE") >= 0 Then '"DELETE" = RightsType.Trim.ToUpper Then
                            retval = TableInfo(I).CanDelete
                        End If
                        Exit For
                    End If
                Next
            End If
        End If
        Return retval
    End Function
    Public Function wordglobal(ByVal changethis As String, ByVal tothat As String, ByVal sentence As String) As String
        '        parameters(changethis, tothat, sentence)
        Do While atword(changethis.ToUpper, sentence.ToUpper) > 0
            '            cmatched = casematch(tothat, subs(sentence, atword(upper(changethis), upper(sentence)), len(changethis)))
            '            sentence = stuff(sentence, atword(upper(changethis), upper(sentence)), len(changethis), cmatched)
        Loop
        '            Return (sentence)
    End Function
    Public Function pronoun(ByVal msex As String, ByVal psentence As String) As String
        '        parameters(msex, psentence)
        '*letters="ABCDEFGHIJKLMNOPQRSTUVWXYzabcdefghijklmnopqrstuvwxyz"
        '        psentence = softstrip(psentence)
        Dim firstlet As Char
        firstlet = msex.Substring(0, 1)
        Select Case firstlet
            Case "F"
                psentence = psentence.Replace("<he>", "she")
                psentence = psentence.Replace("<him>", "her")
                psentence = psentence.Replace("<himself>", "herself")
                psentence = psentence.Replace("<him>self", "herself")
                psentence = psentence.Replace("<he's>", "she's")
                psentence = psentence.Replace("<his>", "her")
                psentence = psentence.Replace(" he ", " she ")
                psentence = psentence.Replace(" himself ", " herself ")
                psentence = psentence.Replace(" him ", " her ")
                psentence = psentence.Replace(" he's ", " she's ")
                psentence = psentence.Replace(" his ", " her ")
            Case "M"
                psentence = psentence.Replace("<he>", "he")
                psentence = psentence.Replace("<him>", "him")
                psentence = psentence.Replace("<himself>", "himself")
                psentence = psentence.Replace("<him>self", "himself")
                psentence = psentence.Replace("<he's>", "he's")
                psentence = psentence.Replace("<his>", "his")
                psentence = psentence.Replace("she", "he")
                psentence = psentence.Replace("herself", "himself")
                psentence = psentence.Replace("her", "him")
                psentence = psentence.Replace("herself", "himself")
                psentence = psentence.Replace("she's", "he's")
                psentence = psentence.Replace("her", "his")

        End Select
        'case upper(substr(msex,1,1))="F"
        '  psentence=wordglobal('<he>','she',psentence)
        '  psentence=wordglobal('<him>','her',psentence)
        '  psentence=wordglobal('<himself>','herself',psentence)
        '  psentence=wordglobal('<him>self','herself',psentence)
        '            psentence = wordglobal("<he's>", "she's", psentence)
        '  psentence=wordglobal('<his>','her',psentence)
        '  psentence=wordglobal('he','she',psentence)
        '  psentence=wordglobal('him','her',psentence)
        '  psentence=wordglobal('himself','herself',psentence)
        '            psentence = wordglobal("he's", "she's", psentence)
        '  psentence=wordglobal('his','her',psentence)
        'case upper(substr(msex,1,1))="M"
        '  psentence=wordglobal('<he>','he',psentence)
        '  psentence=wordglobal('<him>','him',psentence)
        '  psentence=wordglobal('<himself>','himself',psentence)
        '  psentence=wordglobal('<him>self','himself',psentence)
        '            psentence = wordglobal("<he's>", "he's", psentence)
        '  psentence=wordglobal('<his>','his',psentence)
        '  psentence=wordglobal('she','he',psentence)
        '  psentence=wordglobal('her','him',psentence)
        '  psentence=wordglobal('herself','himself',psentence)
        '            psentence = wordglobal("she's", "he's", psentence)
        '  psentence=wordglobal('her','his',psentence)
        '*otherwise
        '*  psentence=wordglobal('<he>','it',psentence)
        '*  psentence=wordglobal('<him>','it',psentence)
        '*  psentence=wordglobal('<himself>','itself',psentence)
        '*  psentence=wordglobal("<he's>","it's",psentence)
        '*  psentence=wordglobal('<his>','its',psentence)
        '*  psentence=wordglobal('she','it',psentence)
        '*  psentence=wordglobal('her','it',psentence)
        '*  psentence=wordglobal('herself','itself',psentence)
        '*  psentence=wordglobal("she's","it's",psentence)
        '*  psentence=wordglobal('her','its',psentence)
        '*  psentence=wordglobal('he','it',psentence)
        '*  psentence=wordglobal('him','it',psentence)
        '*  psentence=wordglobal('himself','itself',psentence)
        '*  psentence=wordglobal("he's","it's",psentence)
        '*  psentence=wordglobal('his','its',psentence)
        '            endcase()
        Return (psentence)
    End Function
    'function global
    '        parameters(changethis, tothat, instring)
    '        outstring = instring
    '        Do While at(changethis, outstring) > 0
    '            outstring = stuff(outstring, at(changethis, outstring), len(changethis), tothat)
    '            enddo()
    '            Return (outstring)

    'function valitime
    '        parameters(tistr)
    '        Private ret, colat, num1, num2, let1, renum
    'ret=False
    'colat=at(':',tistr)
    'if upper(time)="PM" or upper(time)="AM" or upper(time)="1ST" or upper(time)="2ND" or upper(time)="3RD" or upper(time)="FIRST" or upper(time)="SECOND" or upper(time)="THIRD"
    '  repl hour with 0
    '  replace minute1 with 0
    '  replace minute2 with 0
    '  replace am_pm with ' '
    '  ret=True
    '        End If
    '        If time = space(6) Then
    '  repl hour with 0
    '  replace minute1 with 0
    '  replace minute2 with 0
    '  replace monday with False,tuesday with False,wednesday with False,thursday with False,friday with False,saturday with False,sunday with False
    '  replace rmonday with False,rtuesday with False,rwednesday with False,rthursday with False,rfriday with False,rsaturday with False,rsunday with False
    '  replace am_pm with ' '
    '  ret=True
    '        End If
    'if colat>1 and colat<4
    '            num1 = val(subs(tistr, 1, colat - 1))
    '  if num1>=0 and num1<13
    '                num2 = val(subs(tistr, colat + 1))
    '                renum = right(str(100 + num2, 3), 2)
    '                let1 = lower(subs(tistr, colat + 3, 1))
    '    if num2>=0 and num2<60 and let1$"ap" and renum=subs(tistr,colat+1,2)
    '      repl hour with num1
    '      replace minute1 with int(num2/10)
    '      replace minute2 with mod(num2,10)
    '      replace am_pm with let1
    '      ret=True
    '                End If
    '            End If
    '        End If
    'if time<>space(6) and ret
    '  repl ranyper with '    ',ranytime with 0
    '  repl anyper with '    ',anytime with 0
    '        End If
    '        If notret Then
    '  wait window "Type it like this:  12:07p" nowait
    '        End If
    '        Return ret

    'function valitime2
    '        parameters(tistr)
    '        Private ret, colat, num1, num2, let1, renum
    'ret=False
    'colat=at(':',tistr)
    'if colat>=1 and colat<4
    '            num1 = val(subs(tistr, 1, colat - 1))
    '  if num1>0 and num1<13
    '                num2 = val(subs(tistr, colat + 1))
    '                renum = right(str(100 + num2, 3), 2)
    '                let1 = lower(subs(tistr, colat + 3, 1))
    '    if num2>=0 and num2<60 and let1$"ap" and renum=subs(tistr,colat+1,2)
    '      ret=True
    '                End If
    '            End If
    '        End If
    '        If notret Then
    '  wait window "Type it like this:  12:07p" nowait
    '        End If
    '        Return ret

    'function delall
    '        parameters(skel)
    '        Private filnam, ct, emac, z, skd, oops, rets
    '        ct = adir(filnam, skel)
    'if '\'$skel
    '  skd=subs(skel,1,rat('\',skel))
    '        Else
    '            skd = ""
    '        End If
    '        For z = 1 To ct
    '  emac=skd+filnam(z,1]
    '  oops=True
    '            rets = 5
    '  do while oops and rets>0
    '    oops=False
    '    on error oops=True
    '    erase &emac
    '    on error do errhand with lineno()
    '                rets = rets - 1
    '                If oops Then
    '                    st = time()
    '                    Do While st = time()
    '                        enddo()
    '    endif      
    '                enddo()
    'next
    'return True

    'function xkill
    '        Private xdirs, ct, emac, z, skd, oops, rets
    '        ct = adir(xdirs, trimback(datapath) + "\x*.", "D")
    '        For z = 1 To ct
    '  emac3=trimback(datapath)+"\"+xdirs(z,1]+"\PICTURES\*.*"
    '            Erase (emac3)
    '  emac4=trimback(datapath)+"\"+xdirs(z,1]+"\PICTURES"
    '            rmdir(emac4)
    '  emac5=trimback(datapath)+"\"+xdirs(z,1]+"\REVIEWS\*.*"
    '            Erase (emac5)
    '  emac6=trimback(datapath)+"\"+xdirs(z,1]+"\REVIEWS"
    '            rmdir(emac6)
    '  emac=trimback(datapath)+"\"+xdirs(z,1]+"\*.*"
    '            Erase (emac)
    '  emac2=trimback(datapath)+"\"+xdirs(z,1]
    '            rmdir(emac2)
    '        Next
    'return True

    'function wkill
    '        Private wdirs, ct, emac, z, skd, oops, rets
    '        ct = adir(wdirs, trimback(datapath) + "\w*.", "D")
    '        For z = 1 To ct
    '  emac=trimback(datapath)+"\"+wdirs(z,1]+"\*.*"
    '            Erase (emac)
    '  emac2=trimback(datapath)+"\"+wdirs(z,1]
    '            rmdir(emac2)
    '        Next
    'return True

    'function fobsay
    '        cursrow = row()
    '        curscol = col()
    '@ displine,max(0,9-txtwidth(alltrim(objno))) say alltrim(objno)
    '@ displine,10 say progtitle
    '@ displine,50 say target
    '@ displine,62 say iif(priority,iif(is_service,' Obsv ','     '),' Hold')
    '@ cursrow,curscol say ""
    '        Return ""

    'function tone
    '        parameters(fq, du)
    '        Private waswrap
    '        waswrap = _WRAP
    '_WRAP=False
    '        If fq > 19 Then
    '  set bell to fq,max(1,round(du/18,0))
    '  set bell on
    '  ?? chr(7)
    '  set bell off
    '        Else
    '            wc = pauser(du / 18)
    '        End If
    '        _WRAP = waswrap
    'return True

    'function dtos
    '        parameters(dt)
    '        Return str(year(dt), 4) + subs(str(100 + month(dt), 3), 1, 2) + subs(str(100 + day(dt), 3), 1, 2)

    'function readkey2
    '        Return iif(readkey(1) = 3, -1, readkey())

    'function lastkey2
    '        Return iif(readkey(1) = 3orbogus27, -1, lastkey())

    'function activewin
    'Declare Integer GetActiveWindow in Win32API
    '*winfun3=regfn("GetActiveWindow","","I")
    '*wh=callfn(winfun3)
    '        wh = GetActiveWindow()
    '        Return wh

    'function descend
    '        parameters(varitype)
    '        Private vt, ret
    '        vt = type("varitype")
    'do case
    'case vt="C"
    '            ret = varitype
    '            For zv = 1 To len(ret)
    '                ret = stuff(ret, zv, 1, chr(256 - asc(subs(ret, zv, 1))))
    '            Next
    'case vt="D"
    '  return ({^1990-01-01}-dt)+2816787
    'case vt="N"
    '            ret = -varitype
    'case vt="L"
    '            ret = notvaritype
    '            endcase()
    '            Return ret

    'function mkplural
    '        parameters(stupid)
    '        Private retval, lastlet, nextlast
    '        lastlet = right(trim(stupid), 1)
    '        nextlast = substr(stupid, len(trim(stupid)) - 1, 1)
    'do case
    '  case lastlet="y" and not nextlast$"aeiou"
    '            retval = substr(stupid, 1, len(trim(stupid)) - 1) + "ies"
    '  case lastlet="y" and nextlast$"aeiou"
    '            retval = trim(stupid) + "s"
    '  case lastlet="s"
    '            retval = trim(stupid) + "es"
    '            otherwise()
    '            retval = trim(stupid) + "s"
    '            endcase()
    '            Return retval

    'function rayfilled
    '        parameters(ry)
    '        Private ret, zr
    'ret=True
    '        For zr = y To min(y + onepanel - 1, numelem)
    '  ret=retand ry(zr]>0
    '        Next
    '        Return ret

    'function military
    '        parameter(tistr)
    '        Private num1, num2, colat, let1, ret
    'colat=at(':',tistr)
    '        num1 = val(subs(tistr, 1, colat - 1))
    '        num2 = val(subs(tistr, colat + 1))
    '        let1 = lower(subs(tistr, colat + 3, 1))
    'if let1='p' and num1<>12
    '            num1 = num1 + 12
    '        End If
    'if let1='a'and num1=12
    '            num1 = num1 - 12
    '        End If
    'ret=right(str(100+num1,3),2)+':'+right(str(100+num2,3),2)
    '        Return ret

    'function miltoreal
    '        parameter(tistr)
    '        amorpm = "am"
    'colat=at(':',tistr)
    '        num1 = val(subs(tistr, 1, colat - 1))
    '        num2 = subs(tistr, colat + 1)
    '        If num1 > 11 Then
    '            num1 = num1 - 12
    '            amorpm = "pm"
    '        End If
    '        If num1 = 0 Then
    '            num1 = 12
    '        End If
    '        let1 = lower(subs(tistr, colat + 3, 1))
    'ret=str(num1,2,0)+':'+num2+" "+amorpm
    '        Return ret

    'function encryfile
    '        parameters(password, inspec, outspec)
    '        Return cryfile(1, password, inspec, outspec)

    'function decryfile
    '        parameters(password, inspec, outspec)
    '        Return cryfile(-1, password, inspec, outspec)

    'function cryfile
    '        parameters(sign, password, inspec, outspec)
    '        Private inhand, outhand, headbuf, bread, lenpas, z, encochar, wc, ct, inspecadir, doing
    '        ct = adir(inspecadir, inspec)
    '        If ct > 0 Then
    '  cryseed=val("."+ltrim(str(inspecadir(1,2],16)))
    '  sizevari=mod(inspecadir(1,2],2048)
    '            inhand = fopen(inspec)
    '            outhand = fcreate(outspec)
    '  if inhand>=0 and outhand>=0
    '                bread = 1
    '                tbread = 0
    '                Do While bread > 0
    '                    headbuf = fread(inhand, 1024)
    '                    bread = len(headbuf)
    '                    tbread = tbread + bread
    '                    If bread > 0 Then
    '                        lenpas = len(password)
    '                        For z = 1 To bread
    '          passpiece=(asc(subs(password,1+mod(z-1,lenpas)))+(sizevari-(z+z+z)))    &&+cryrand())
    '          if mod(z,2)=0
    '                                passpiece = -passpiece
    '                            End If
    '                            If sign <= 0 Then
    '                                passpiece = -passpiece
    '                            End If
    '          encochar=chr(mod(asc(subs(headbuf,z,1))+passpiece,256))
    '          =fwrite(outhand,encochar,1)
    '                        Next
    '                    End If
    '                    enddo()
    '    =fclose(outhand)
    '    =fseek(inhand,0,0)
    '    release window tbar
    '    * uncomment this code to blank out file before deleting
    '    * in case undelete utilities become a security issue
    '    * pseudobuf=repl(chr(223),4096)
    '    * bmax=inspecadir(1,2]
    '    * do while bmax>0
    '    *   bread=min(bmax,4096)
    '    *   bmax=bmax-min(bmax,4096)
    '    *   =fwrite(inhand,pseudobuf,bread)
    '    * enddo
    '    =fclose(inhand)
    '    retval=True
    '  else
    '                    wc = timedmessage("Unable to " + doing + " file.  Please contact support personnel")
    '    retval=False
    '  endif
    '        Else
    '            wc = timedmessage("File not found.  Please contact support personnel")
    '  retval=False
    '        End If
    '        Return retval

    'function cryrand
    '        Private retval
    '        retval = 0
    'do while retval<1 or retval>255
    '            cryseed = cryseed * 997
    '            cryseed = cryseed - int(cryseed)
    '            retval = 1 + int(255 * cryseed)
    '            enddo()
    '            Return retval

    'function copyall
    '        parameters(skel, destdir)
    '        Private filnam, ct, emac, z, skd, dst, src
    '* skel must be filespec using wildcard, not just directory name
    '        ct = adir(filnam, skel)
    '        skd = skel
    'if '\'$skel
    '  skd=subs(skel,1,rat('\',skel)-1)
    '        End If
    '        For z = 1 To ct
    '  emac=filnam(z,1]
    '  src=(skd+'\'+emac)
    '  dst=(destdir+'\'+emac)
    '  copy file &src to &dst
    '        Next
    'return True

    'function scanfor
    '        parameters(topdir, filnam)
    '        Private retval, workray, workray2, z, z2, dirs, dirs2
    '        topdir = trim(topdir) + iif(right(trim(topdir), 1) = "\", "", "\")
    '        retval = ""
    '        If isfile(topdir + filnam) Then
    '            retval = topdir
    '        Else
    '            cursize = adir(wd, topdir + "*.*", "D")
    '            masterdex = 1
    '  declare master(masterdex]
    '            master((masterdex] = topdir)
    '            p2dex = 1
    '            For z = 1 To cursize
    '    if wd(z,1]<>"."
    '      if "D"$wd(z,5]
    '                        masterdex = masterdex + 1
    '        declare master(masterdex]
    '        master(masterdex]=topdir+wd(z,1]
    '        if isfile(master(masterdex]+'\'+filnam)
    '          retval=master(masterdex]
    '          exit
    '                        End If
    '                    End If
    '                End If
    '            Next
    '  do while p2dex<masterdex and ""=retval
    '                p2dex = p2dex + 1
    '    cursize=adir(wd,master(p2dex]+"\*.*","D")
    '                For z = 1 To cursize
    '      if wd(z,1]<>"."
    '        if "D"$wd(z,5]
    '                            masterdex = masterdex + 1
    '          declare master(masterdex]
    '          master(masterdex]=master(p2dex]+"\"+wd(z,1]
    '          if isfile(master(masterdex]+'\'+filnam)
    '            retval=master(masterdex]
    '            exit
    '                            End If
    '                        End If
    '                    End If
    '                Next
    '                enddo()
    'endif
    '        Return retval

    'function scalwid
    '        Private wc, rowdx, tmpf
    '        wc = afields(tmpf)
    '        rowdx = 1 + int(ascan(tmpf, "SCALESTEP") / 16)
    'return tmpf(rowdx,3]

    'function fulvared
    '        Private retvl
    '        retvl = varread()
    '        If TYPE(retvl) = "U" Then
    '  retvl=alias()+'.'+retvl
    '        End If
    '        Return retvl

    'function caphigh
    'Declare Integer GetSystemMetrics in Win32API Integer
    '*winfun3=regfn("GetSystemMetrics","I","I")
    '*wh=callfn(winfun3,4)
    '        wh = GetSystemMetrics(4)
    '        Return wh

    'function okclicond
    'parameters cstr
    '        Private selebak, ret
    'selebak=ltrim(str(select(),5))
    '        sele(clients)
    'ret= ""=trim(staff.secuspeci2) or type(staff.secuspeci2)="L"
    'sele &selebak
    '        Return ret

    'function whocall
    '        parameters(grands)
    '        If parameters() < 1 Then
    '            grands = 0
    '        End If
    '        Private ret, dx
    '        dx = 1
    '        Do While "" <> program(dx)
    '            dx = dx + 1
    '            enddo()
    '            dx = dx - (3 + grands)
    '            If dx > 0 Then
    '                ret = program(dx)
    '            Else
    '                ret = ""
    '            End If
    '            Return ret

    'function stdphone
    'parameters in
    '        Private wk
    'wk=in
    '        wk = ltrim(wk)
    '        If wk = "1" Then
    '            wk = subs(wk, 2)
    '        End If
    '        wk = ltrim(wk)
    'if wk='-'
    '            wk = subs(wk, 2)
    '        End If
    '        wk = ltrim(wk)
    'if len(trim(wk))<9 and not '('$wk
    '            wk = "(   ) " + wk
    '        End If
    '        If wk <> "(" Then
    '            wk = "(" + subs(wk, 1, 3) + ") " + ltrim(subs(wk, 4))
    '  if subs(wk,7,1)$'/\-.'
    '                wk = stuff(wk, 7, 1, "")
    '            End If
    '  if not subs(wk,10,1)='-'
    '                wk = stuff(wk, 10, 0, "-")
    '            End If
    '            If len(trim(wk)) > 14 Then
    '    if subs(wk,15,1)$'1234567890'
    '                    wk = stuff(wk, 15, 0, "x")
    '                End If
    '            End If
    '        End If
    '        Return wk

    'function makesig
    '        parameters(stafkey, pnotekey)
    '        Private retval, mask1, mask2, tmp
    '*mask1=ltrim(str(111159*(1/7),17,12)
    'mask2=ltrim(str((stafkey+.5)**(1/2),19,12))
    '        tmp = encrypt(pnotekey, ltrim(str(111159 * (1 / 7), 17, 12)))
    '        retval = encrypt(tmp, mask2)
    '        Return retval

    Public Function verifysig(ByRef sig As String, ByRef stafkey As Integer, ByRef pnotekey As Integer) As Boolean
        'parameters(sig, stafkey, pnotekey)
        Dim mask1, mask2, tmp, tmp2
        Dim retval As Boolean
        If sig.Equals(System.DBNull.Value) Or stafkey.Equals(System.DBNull.Value) Or pnotekey.Equals(System.DBNull.Value) Then
            retval = False
        Else
            'mask2=ltrim(str((stafkey+.5)**(1/2),19,12))
            mask2 = (stafkey + 0.5) ^ (1 / 2).ToString.Trim
            tmp = decrypt(sig, mask2)
            tmp2 = decrypt(tmp, 111159 * (1 / 7).ToString.Trim)
            retval = tmp2 = pnotekey
        End If
        Return retval
    End Function
    Public Function trimback(ByVal b4 As String) As String
        Dim chop_me As String
        chop_me = b4.Trim
        If chop_me.Substring(chop_me.Length - 1, 1) = "\" Then
            chop_me = chop_me.Substring(1, chop_me.Length - 2)
        End If
        '        chop_me = trim(chop_me)
        '        If asc(right(chop_me, 1)) = 0 Then
        '            chop_me = subs(chop_me, 1, len(chop_me) - 1)
        '        End If
        '        lastchris = subst(chop_me, len(chop_me), 1)
        '        If lastchris = "\" Then
        '            fidel = substr(chop_me, 1, len(chop_me) - 1)
        '            chop_me = fidel
        '        End If
        Return chop_me
    End Function
    Public Function addbs(ByVal b4 As String) As String

        Dim chop_me As String
        chop_me = b4.Trim
        If Not chop_me.Substring(chop_me.Length - 1, 1) = "\" Then
            chop_me = chop_me + "\"
        End If
        '        If asc(right(chop_me, 1)) = 0 Then
        '            chop_me = subs(chop_me, 1, len(chop_me) - 1)
        '        End If
        '        lastchris = subst(chop_me, len(chop_me), 1)
        '        If lastchris = "\" Then
        '            fidel = substr(chop_me, 1, len(chop_me) - 1)
        '            chop_me = fidel
        '        End If
        '        chop_me = chop_me + "\"
        Return chop_me
    End Function

    'function breakout
    '        parameters(memo, width, font, size, style)
    '        Public outray
    '        startline = 1
    '        endline = 1
    '        lineno = 1
    '        memo = trim(memo)
    '        Do While "" <> memo
    '            words = 0
    '            wid = 0
    '            linestr = ""
    '  cr=False
    '  lastline=False
    '  do while wid<width and linestr<>memo
    '                words = words + 1
    '                wasendline = endline
    '    endline=at(' ',memo,words)
    '    *if endline-words>width
    '    *  endline=words+width
    '    *endif
    '                endpara = at(chr(13), memo)
    '    if endpara>0 and endpara<endline
    '                    endline = endpara
    '                    If subs(memo, endline + 1, 1) = chr(10) Then
    '                        endline = endline + 1
    '                    End If
    '                    linestr = subs(memo, 1, endline)
    '      cr=True
    '      exit
    '                End If
    '                If endline = 0 Then
    '                    endline = len(memo)
    '                    linestr = memo
    '      lastline=True
    '                Else
    '                    linestr = subs(memo, 1, endline)
    '                End If
    '                wid = txtwidth(linestr, font, size, style)
    '                enddo()
    '                If wid > width Then
    '                    endline = wasendline
    '                End If
    '  if words=1 and not cr and not lastline
    '                    endline = wid
    '                    linestr = subs(memo, 1, endline)
    '                    wid = txtwidth(linestr, font, size, style)
    '    do case
    '    case wid>width
    '                        Do While wid > width
    '                            endline = endline - 1
    '                            linestr = subs(memo, 1, endline)
    '                            wid = txtwidth(linestr, font, size, style)
    '                            enddo()
    '    case wid<width
    '                            Do While wid < width
    '                                endline = endline + 1
    '                                linestr = subs(memo, 1, endline)
    '                                wid = txtwidth(linestr, font, size, style)
    '                                enddo()
    '                                endline = endline - 1
    '                                endcase()
    '  else
    '    do while subs(memo,endline+1,1)=' '
    '                                    endline = endline + 1
    '                                    enddo()
    '  endif
    '  declare outray(lineno]
    '                outray((lineno] = trim(subs(memo, 1, endline)))
    '  do while right(outray(lineno],2)=chr(13)+chr(10)
    '    outray(lineno]=subs(outray(lineno],1,len(outray(lineno])-2)
    '    outray(lineno]=trim(outray(lineno])
    '                    enddo()
    '  do while right(outray(lineno],1)=chr(13)
    '    outray(lineno]=subs(outray(lineno],1,len(outray(lineno])-1)
    '    outray(lineno]=trim(outray(lineno])
    '                        enddo()
    '                        lineno = lineno + 1
    '                        memo = subs(memo, endline + 1)
    '                        enddo()
    '                        Return lineno - 1

    'Function activate
    'LPARAMETERS tnChannel, tcAction, tcItem,;
    '        txData(, tcFormat, tnAdvise)

    '        LOCAL(lnWindowState)

    '        If tcAction = "INITIATE" Then
    '	*-- Show the application on top
    '	_SCREEN.Visible = False
    '            lnWindowState = _SCREEN.WindowState
    '            If lnWindowState = 1 Then
    '		*-- The application is minimized.
    '		*   Show it in normal state.
    '                lnWindowState = 2
    '            End If
    '            _SCREEN.WindowState = 1
    '	_SCREEN.Visible = True
    '	*-- Restore the application state.
    '            _SCREEN.WindowState = lnWindowState
    '        End If
    'RETURN True

    'function longtoshort
    '        parameters(longdir)
    '        longdir = longdir + chr(0)
    '        short2 = space(256)
    '        lenpath = 256
    '  GetShortPathName(longdir,@short2,lenpath)
    '        short2 = substr(short2, 1, len(trim(short2)) - 1)
    '        Return short2

    Public Function isfile(ByVal fn As String) As Boolean
        'parameters(fn)
        'Dim hp, ret, hc As String
        If File.Exists(fn) Then
            Return True
        Else
            Return False
        End If
        'hp=set("PATH")
        'set path to
        'hc=set("COMPATIBLE")
        'set compatible on
        '    ret = File(fn)
        'set path to "&hp"
        'set compatible &hc
        '    Return ret
    End Function
    'function oldfsize
    '        parameters(fn)
    '        Private hp, ret, hc
    'hc=set("COMPATIBLE")
    'set compatible off
    '        ret = fsize(fn)
    'set compatible &hc
    '        Return ret

    'FUNCTION IS_RUN
    '        LPARAMETER(pctitle)
    'DECLARE INTEGER GetActiveWindow IN Win32API
    'DECLARE INTEGER GetWindow IN Win32API;
    '  INTEGER hwnd, INTEGER dflag
    'DECLARE INTEGER GetWindowText IN Win32API ;
    '  INTEGER hwnd, STRING @lptstr, INTEGER cbmax
    'LOCAL lnhwnd, lnnext, lldone, lctitle_bar, lcsearchfor,;
    '        lntext_len()
    '        lcsearchfor = UPPER(ALLTRIM(pctitle))
    '        lnhwnd = GetActiveWindow()
    '        lnnext = 2
    'lldone = False
    '        lctitle_bar = ""
    '        Do While Not lldone
    '            If Not EMPTY(lnhwnd) Then
    '                lctitle_bar = SPACE(200) + CHR(0)
    '    lntext_len = GetWindowText(lnhwnd, @lctitle_bar, 200)
    '                lctitle_bar = UPPER(LEFT(lctitle_bar, lntext_len))
    '    lldone = (lcsearchfor $ lctitle_bar)
    '                If Not lldone Then
    '                    lnhwnd = GetWindow(lnhwnd, lnnext)
    '                End If
    '            Else
    '    lldone = True
    '            End If
    '  *wc=timedmessage(lctitle_bar,0,"Hoo")
    '            ENDDO()
    '            Return lnhwnd

    'function swaprgb
    '        parameters(src)
    '        local(ret)
    'ret=subs(src,1,4)+subs(src,at(',',src,3)+1,at(')',src)-(1+at(',',src,3)))+','+subs(src,5,at(',',src,3)-5)+")"
    '        Return ret

    'function rgbfore
    '        parameters(src)
    '        local(ret)
    'ret=subs(src,5,at(',',src,3)-5)
    '        Return ret

    'function rgbback
    '        parameters(src)
    '        local(ret)
    'ret=subs(src,at(',',src,3)+1,at(')',src)-(1+at(',',src,3)))
    '        Return ret

    'function addtofore
    '        lparameters(preval, shades)
    '        local(r, g, b, r2, g2, b2, wkvl)
    '        wkvl = preval
    '        r = val(rgbparm(preval, 1))
    '        g = val(rgbparm(preval, 2))
    '        b = val(rgbparm(preval, 3))
    '        r2 = round(max(0, min(255, r + shades)), 0)
    '        g2 = round(max(0, min(255, g + shades)), 0)
    '        b2 = round(max(0, min(255, b + shades)), 0)
    'return "RGB("+ltrim(str(r2,3))+','+ltrim(str(g2,3))+','+ltrim(str(b2,3))+','+subs(preval,at(',',preval,3)+1)

    'function addtoback
    '        lparameters(preval, shades)
    '        local(r, g, b, r2, g2, b2, wkvl)
    '        wkvl = preval
    '        r = val(rgbparm(preval, 4))
    '        g = val(rgbparm(preval, 5))
    '        b = val(rgbparm(preval, 6))
    '        r2 = round(max(0, min(255, r + shades)), 0)
    '        g2 = round(max(0, min(255, g + shades)), 0)
    '        b2 = round(max(0, min(255, b + shades)), 0)
    'return "RGB("+ltrim(str(r2,3))+','+ltrim(str(g2,3))+','+ltrim(str(b2,3))+','+subs(preval,at(',',preval,3)+1)

    'function darkenfore
    '        lparameters(preval, pct)
    '        local(r, g, b, r2, g2, b2, wkvl)
    '        wkvl = preval
    '        r = val(rgbparm(preval, 1))
    '        g = val(rgbparm(preval, 2))
    '        b = val(rgbparm(preval, 3))
    '        r2 = round(max(0, min(255, r - (255 * pct / 100))), 0)
    '        g2 = round(max(0, min(255, g - (255 * pct / 100))), 0)
    '        b2 = round(max(0, min(255, b - (255 * pct / 100))), 0)
    'return "RGB("+ltrim(str(r2,3))+','+ltrim(str(g2,3))+','+ltrim(str(b2,3))+','+subs(preval,at(',',preval,3)+1)

    'function rgbparm
    '        parameters(src, pno)
    '        local(ret)
    'do case
    'case pno=1
    '  ret=subs(src,5,at(',',src)-5)
    'case pno=6
    '  ret=subs(src,at(',',src,5)+1,at(')',src)-(1+at(',',src,5)))
    '            otherwise()
    '  ret=subs(src,at(',',src,pno-1)+1,at(',',src,pno)-(1+at(',',src,pno-1)))
    '            endcase()
    '            Return ret

    'function rgbback
    '        parameters(src)
    '        local(ret)
    'ret=subs(src,at(',',src,3)+1,at(')',src)-(1+at(',',src,3)))
    '        Return ret

    'function intensifyfore
    '        lparameters(preval, pct)
    '        local(r, g, b, r2, g2, b2, wkvl)
    '        wkvl = preval
    '        r = val(rgbparm(preval, 1))
    '        g = val(rgbparm(preval, 2))
    '        b = val(rgbparm(preval, 3))
    '        r2 = round(max(0, min(255, r * ((100 + pct) / 100))), 0)
    '        g2 = round(max(0, min(255, g * ((100 + pct) / 100))), 0)
    '        b2 = round(max(0, min(255, b * ((100 + pct) / 100))), 0)
    'return "RGB("+ltrim(str(r2,3))+','+ltrim(str(g2,3))+','+ltrim(str(b2,3))+','+subs(preval,at(',',preval,3)+1)

    'function tweakcontrast
    '        parameters(hc, lc)
    '        local(native, tcn, try1, tc1, try2, tc2, try3, tc3, try4, tc4, ret, best, try5, tc5)
    '        tcn = abs(val(rgbparm(hc, 1)) - val(rgbparm(hc, 4))) + abs(val(rgbparm(hc, 2)) - val(rgbparm(hc, 5))) + abs(val(rgbparm(hc, 3)) - val(rgbparm(hc, 6)))
    '        If tcn > abs(val(rgbparm(hc, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(hc, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(hc, 3)) - val(rgbparm(lc, 3))) Then
    '            tcn = abs(val(rgbparm(hc, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(hc, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(hc, 3)) - val(rgbparm(lc, 3)))
    '        End If
    '        try1 = intensifyfore(hc, 40)
    '        tc1 = abs(val(rgbparm(try1, 1)) - val(rgbparm(try1, 4))) + abs(val(rgbparm(try1, 2)) - val(rgbparm(try1, 5))) + abs(val(rgbparm(try1, 3)) - val(rgbparm(try1, 6)))
    '        If tc1 > abs(val(rgbparm(try1, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try1, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try1, 3)) - val(rgbparm(lc, 3))) Then
    '            tc1 = abs(val(rgbparm(try1, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try1, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try1, 3)) - val(rgbparm(lc, 3)))
    '        End If
    '        If tc1 > tcn Then
    '            best = tc1
    '            ret = try1
    '        Else
    '            best = tcn
    '            ret = hc
    '        End If
    '        try2 = darkenfore(hc, 25)
    '        tc2 = abs(val(rgbparm(try2, 1)) - val(rgbparm(try2, 4))) + abs(val(rgbparm(try2, 2)) - val(rgbparm(try2, 5))) + abs(val(rgbparm(try2, 3)) - val(rgbparm(try2, 6)))
    '        If tc2 > abs(val(rgbparm(try2, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try2, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try2, 3)) - val(rgbparm(lc, 3))) Then
    '            tc2 = abs(val(rgbparm(try2, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try2, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try2, 3)) - val(rgbparm(lc, 3)))
    '        End If
    '        If tc2 > best Then
    '            best = tc2
    '            ret = try2
    '        End If
    '        try3 = intensifyfore(hc, -29)
    '        tc3 = abs(val(rgbparm(try3, 1)) - val(rgbparm(try3, 4))) + abs(val(rgbparm(try3, 2)) - val(rgbparm(try3, 5))) + abs(val(rgbparm(try3, 3)) - val(rgbparm(try3, 6)))
    '        If tc3 > abs(val(rgbparm(try3, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try3, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try3, 3)) - val(rgbparm(lc, 3))) Then
    '            tc3 = abs(val(rgbparm(try3, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try3, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try3, 3)) - val(rgbparm(lc, 3)))
    '        End If
    '        If tc3 > best Then
    '            best = tc3
    '            ret = try3
    '        End If
    '        try4 = darkenfore(hc, -25)
    '        tc4 = abs(val(rgbparm(try4, 1)) - val(rgbparm(try4, 4))) + abs(val(rgbparm(try4, 2)) - val(rgbparm(try4, 5))) + abs(val(rgbparm(try4, 3)) - val(rgbparm(try4, 6)))
    '        If tc4 > abs(val(rgbparm(try4, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try4, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try4, 3)) - val(rgbparm(lc, 3))) Then
    '            tc4 = abs(val(rgbparm(try4, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try4, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try4, 3)) - val(rgbparm(lc, 3)))
    '        End If
    '        If tc4 > best Then
    '            best = tc4
    '            ret = try4
    '        End If
    '        try5 = darkenfore(hc, -40)
    '        tc5 = abs(val(rgbparm(try5, 1)) - val(rgbparm(try5, 4))) + abs(val(rgbparm(try5, 2)) - val(rgbparm(try5, 5))) + abs(val(rgbparm(try5, 3)) - val(rgbparm(try5, 6)))
    '        If tc5 > abs(val(rgbparm(try5, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try5, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try5, 3)) - val(rgbparm(lc, 3))) Then
    '            tc5 = abs(val(rgbparm(try5, 1)) - val(rgbparm(lc, 1))) + abs(val(rgbparm(try5, 2)) - val(rgbparm(lc, 2))) + abs(val(rgbparm(try5, 3)) - val(rgbparm(lc, 3)))
    '        End If
    '        If tc5 > best Then
    '            ret = try5
    '        End If
    '        Return ret

    'function pickfly
    '        lparameters(row, col, var, pickfield, boxlen, psize)
    '        If parameters() < 6 Then
    '            psize = picklistmedm
    '        End If
    '@ row,col class hdspickfly
    '        pct = _SCREEN.activeform.Pageframe1.Pagecount
    'cno=_SCREEN.activeform.Pageframe1.Pages(pct].controlcount
    'if val(secure(123])<=userlevel
    '  _SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].addstatus=2
    '        Else
    '  _SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].addstatus=0
    '        End If
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].controlsource=var
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].fontname="Arial"
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].fontsize=psize
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].height=int(psize*2.4)
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].fontbold= "B"$pickliststyle
    '*_SCREEN.Pageframe1.Pages(pct].controls(cno].refresh()
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].pick_field=upper(pickfield)
    '        If parameters() > 4 Then
    '  _SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].width=boxlen*fontmetric(6,"Arial",psize,pickliststyle)
    '        End If
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].doinit()
    '_SCREEN.activeform.Pageframe1.Pages(pct].controls(cno].visible=True
    'return _SCREEN.activeform.Pageframe1.Pages(pct].controls(cno]

    'function isdrive
    '* returns -1 for Drive isn't there
    '* returns 0 for Drive isn't ready (no floppy in drive, no CD in drive)
    '* returns 1 for CDROM (with disk in drive) or read only 
    '* returns 2 for writeble drive (floppies with writeable disks return 2 as well)
    '        lparameters(drvlet)
    '        local(FS_Obj, Drv_Obj, retme, tempcheck)
    '        retme = -1
    '        m.FS_Obj = createobject("Scripting.FileSystemObject")
    '        For Each m.Drv_Obj In m.FS_Obj.Drives
    '            If upper(m.drv_Obj.Driveletter) = upper(alltrim(drvlet)) Then
    '                With m.Drv_Obj
    '	  if not (.IsReady)
    '                        retme = 0
    '                    Else
    '                        If alltrim(.FileSystem) = "CDFS" Then
    '                            retme = 1
    '                        Else
    '                            If isfile(.DriveLetter + ":\TESTD.TXT") Then
    '                                killmeplz = .DriveLetter + ":\TESTD.TXT"
    '		    erase &killmeplz
    '                            End If
    '                            tempcheck = fcreate(.DriveLetter + ":\TESTD.TXT")
    '                            If tempcheck = -1 Then
    '                                retme = 1
    '                            Else
    '                                fclose(tempcheck)
    '                                retme = 2
    '                            End If
    '                        End If
    '                    End If
    '                    endwith()
    '    exit
    '  endif  
    '            endfor()
    '            Return retme

    'function v6datetime
    '        parameters(yr, mn, dy)
    'return dtot(ctod("^"+str(yr,4)+'-'+str(mn,2)+'-'+str(dy,2)))

    'function v6date
    '        parameters(yr, mn, dy)
    'return ctod("^"+str(yr,4)+'-'+str(mn,2)+'-'+str(dy,2))

    'function setunits
    'replace units with (hours*60)+minutes
    'return True

    'function rse_title
    '        wc = seek(billing.billcode, "BILLCODE", "BILLCODE")
    'replace title with billcode.title
    'return True

    'function rse_name
    '        wc = seek(billing.clientno, "CLIENTS", "CLIENTNO")
    'replace lastname with clients.lname, firstname with clients.fname
    'return True

    'function rse_units
    'replace units with (hours*60)+minutes
    'return True

    'function pauser
    '        parameters(numsecs)
    '        premid = 0
    '        If seconds() + numsecs + 0.2 > 86400 Then
    '            premid = 86400 - seconds()
    '        End If
    '        Do While seconds() > 86400 - (numsecs + 0.2)
    '            enddo()
    '            stt = seconds()
    '            Do While seconds() - stt < numsecs - premid
    '                enddo()
    'return True

    'function acoldel
    '        parameters(ray, colno)
    '        ncol = alen(ray, 2)
    '        nrow = alen(ray, 1)
    'dimension ray(nrow*ncol]
    '        For z = nrow To 1 Step -1
    '            adel(ray, ((z - 1) * ncol) + colno)
    '        Next
    'dimension ray(nrow,ncol-1]
    '        Return ray

    'function acolcopy
    '        parameters(ray, colno, targ)
    '        ncol = alen(ray, 2)
    '        nrow = alen(ray, 1)
    'dimension &targ.(nrow]
    '        For z = nrow To 1 Step -1
    '  &targ.(z]=ray(z,colno]
    '        Next
    '        Return targ

    '*I know this is a lot of crap..  but I need it. -Joe

    'DEFINE CLASS Registry AS Custom
    '#DEFINE MAX_INI_BUFFERSIzE 256
    '#DEFINE MAX_INI_ENUM_BUFFERSIzE 16000
    '#DEFINE ERROR_SUCCESS               0
    '#DEFINE REG_NONE					0    && Undefined Type (default)
    '#DEFINE REG_Sz						1	 && Regular Null Terminated String
    '#DEFINE REG_BINARY					3    && ??? (unimplemented) 
    '#DEFINE REG_DWORD					4    && Long Integer value
    '#DEFINE MULTI_Sz					7	 && Multiple Null Term Strings (not implemented)


    'FUNCTION Init

    '*** Open Registry Key
    'DECLARE INTEGER RegOpenKey ;
    '        IN Win32API ;
    '        INTEGER nHKey,;
    '        STRING cSubKey,;
    '        INTEGER @nHandle

    '*** Create a new Key
    'DECLARE Integer RegCreateKey ;
    '        IN Win32API ;
    '        INTEGER nHKey,;
    '        STRING cSubKey,;
    '        INTEGER @nHandle

    '*** Close an open Key
    'DECLARE Integer RegCloseKey ;
    '        IN Win32API ;
    '        INTEGER nHKey

    '*** Delete a key (path)
    'DECLARE INTEGER RegDeleteKey ;
    '        IN Win32API ;
    '        INTEGER nHKEY,;
    '        STRING cSubkey

    '*** Delete a value from a key
    'DECLARE INTEGER RegDeleteValue ;
    '        IN Win32API ;
    '        INTEGER nHKEY,;
    '        STRING cEntry

    '        ENDPROC()
    '* LoadRegistryDLLs

    '************************************************************************
    '* Registry :: WriteRegistryString
    '*********************************
    '***  Function: Reads a string value from the registry.
    '***      Pass: tnHKEY    -  HKEY value (in CGIServ.h)
    '***            tcSubkey  -  The Registry subkey value
    '***            tcEntry   -  The actual Key to write to
    '***            tcValue   -  Value to write or .NULL. to delete key
    '***            tlCreate  -  Create if it doesn't exist
    '***    Assume: Use with extreme caution!!! Blowing your registry can
    '***            hose your system!
    '***    Return: True or .NULL. on error
    '************************************************************************
    'FUNCTION WriteRegistryString
    '        LPARAMETERS(tnHKey, tcSubkey, tcEntry, tcValue, tlCreate)
    '        LOCAL(lnRegHandle, lnResult, lnSize, lcDataBuffer, tnType)

    '        tnHKey = IIF(type("tnHKey") = "N", tnHKey, HKEY_LOCAL_MACHINE)

    '        lnRegHandle = 0

    'lnResult=RegOpenKey(tnHKey,tcSubKey,@lnRegHandle)
    'IF lnResult#ERROR_SUCCESS
    '            If !tlCreate Then
    '      RETURN .NULL.
    '            Else
    '      lnResult=RegCreateKey(tnHKey,tcSubKey,@lnRegHandle)
    '      IF lnResult#ERROR_SUCCESS
    '         RETURN .NULL.
    '                End If
    '            End If
    '        End If

    '*** Need to define here specifically for Return Type!
    '*** Here lpbData is STRING.
    'DECLARE INTEGER RegSetValueEx ;
    '        IN Win32API ;
    '        INTEGER nHKey,;
    '        STRING lpszEntry,;
    '        INTEGER dwReserved,;
    '        INTEGER fdwType,;
    '        STRING lpbData,;
    '        INTEGER cbData

    '*** Check for .NULL. which means delete key
    '        If !ISNULL(tcValue) Then
    '  *** Nope - write new value
    '            lnSize = LEN(tcValue)
    '  lnResult=RegSetValueEx(lnRegHandle,tcEntry,0,REG_Sz,;
    '                         tcValue,lnSize)
    '        Else
    '  *** DELETE THE KEY
    '            lnResult = RegDeleteValue(lnRegHandle, tcEntry)
    '        End If

    '=RegCloseKey(lnRegHandle)

    'IF lnResult#ERROR_SUCCESS
    '   RETURN .NULL.
    '        End If

    'RETURN True
    '        ENDPROC()
    '* WriteRegistryString

    '************************************************************************
    '* Registry :: DeleteRegistryKey
    '*********************************
    '***  Function: Deletes a registry key. Note this does not delete
    '***            an entry but the key (ie. a path node). 
    '***            Use WriteRegistryString/Int with a .NULL. to 
    '***            Delete an entry.
    '***      Pass: tnHKey    -   Registry Root node key
    '***            tcSubkey  -   Path to clip
    '***    Return: True or .NULL.
    '************************************************************************
    'FUNCTION DeleteRegistryKey
    '        LPARAMETERS(tnHKEY, tcSubKey)
    '        LOCAL(lnResult, lnRegHandle)

    '        tnHKey = IIF(type("tnHKey") = "N", tnHKey, HKEY_LOCAL_MACHINE)

    '        lnRegHandle = 0

    'lnResult=RegOpenKey(tnHKey,tcSubKey,@lnRegHandle)
    'IF lnResult#ERROR_SUCCESS
    '   *** Key doesn't exist or can't be opened
    '   RETURN .NULL.
    '        End If

    '        lnResult = RegDeleteKey(tnHKey, tcSubKey)

    '=RegCloseKey(lnRegHandle)

    'IF lnResult#ERROR_SUCCESS
    '   RETURN .NULL.
    '        End If

    'RETURN True
    '        ENDPROC()
    '* DeleteRegistryKey


    '        ENDDEFINE()

    'function readtextMemo
    '        If type("_screen.activeform.activecontrol") <> "U" Then
    '            curget = _SCREEN.activeform.activecontrol
    '    if alltrim(upper(curget.baseclass)) == "EDITBOX"
    '                hoo = getfile("txt", "Select a text file", "Open")
    '                If len(hoo) > 0 Then
    '                    f = fopen(hoo)
    '                    size = fseek(f, 0, 2)
    '                    fseek(f, 0, 0)
    '                    buffer = fread(f, size)
    '                    fclose(f)
    '                    curget.value = stuff(curget.value, curget.selstart + 1, curget.sellength, buffer)
    '                    curget.sellength = 0
    '                End If
    '            End If
    '        End If


    'function writetextMemo
    '        If type("_screen.activeform.activecontrol") <> "U" Then
    '            curget = _SCREEN.activeform.activecontrol
    '	if alltrim(upper(curget.baseclass)) == "EDITBOX"
    '                hoo = getfile("txt", "Select a text file", "Save")
    '                If len(hoo) > 0 Then
    '                    f = fcreate(hoo)
    '                    fwrite(f, curget.value)
    '                    fclose(f)
    '                End If
    '            End If
    '        End If

    'function setdateform
    '        parameters(df)
    'do case
    'case parameters()=0
    'case df="AMERICAN"
    '  set date AMERICAN
    'case df="BRITISH"
    '  set date BRITISH
    'case df="ANSI"
    '  set date ANSI
    'case df="GERMAN"
    '  set date GERMAN
    'case df="ITALIAN"
    '  set date ITALIAN
    '            endcase()
    '            If df = "AMERICAN" Then
    '                numb = "#"
    '            Else
    '                numb = "No."
    '            End If
    'if sysinfo->dateformat<>"AMERICAN"
    '                pgm = "Programme"
    '            Else
    '                pgm = "Program"
    '            End If
    'return True

    '            proc(check)
    '            xduh = bar()
    'ejx=''
    '            For z = 1 To fcount()
    '                If mrkbar("mypop", z) Then
    '                    If len(ejx + "," + myray(z, 1)) < 1000 Then
    '                        ejx = ejx + "," + myray(z, 1)
    '                    End If
    '                End If
    '            Next

    '            proc(enable)
    '            x = 0
    '            For z = 1 To fcount()
    '                If mrkbar("mypop", z) Then
    '                    x = x + 1
    '                End If
    '            Next
    'if (not enable) or (x>0)
    '  @ 9.1,(wcols()-32)/2 get close ;
    '    size 2,15,2 ;
    '    font "MS Sans Serif", 9 ;
    '    style "B" ;
    '                picture("@*HT Browse;\?Cancel")
    '  enable=True
    '            Else
    '  @ 9.1,(wcols()-32)/2 get close ;
    '    size 2,15,2 ;
    '    font "MS Sans Serif", 9 ;
    '    style "B" ;
    '                picture("@*HT \\Browse;\?Cancel")
    '  enable=False
    '            End If

    '            proc(disable)
    'enable=False
    'escaped=True

    'function fileCount
    '  *returns the number of files in a directory and all subdirs..
    '        parameters(path)
    '        Private count, fArray, len, i
    '        count = -1
    '        If directory(path) Then
    '            path = addback(path)
    '            count = 0
    '            adir(fArray, path + "*.*", "D")
    '            For i = 1 To alen(fArray, 1)
    '      if "D" $ upper(fArray(i, 5])
    '        if left(fArray(i,1], 1) <> "."
    '          count = count + fileCount(path + fArray(i,1])
    '                    End If
    '                Else
    '                    count = count + 1
    '                End If
    '            Next
    '        End If
    '        Return count

    'function getDirSize
    '  *returns the total size of all files in a directory and all subdirs..
    '        parameters(path)
    '        Private size, fArray, i
    '        size = 0
    '        If directory(path) Then
    '            path = addback(path)
    '            adir(fArray, path + "*.*", "D")
    '            For i = 1 To alen(fArray, 1)
    '      if "D" $ upper(fArray(i, 5])
    '        if left(fArray(i,1], 1) <> "."
    '          size = size + getDirSize(path + fArray(i,1])
    '                    End If
    '                Else
    '        size = size + fArray(i, 2]
    '                End If
    '            Next
    '        End If
    '        Return size

    '        procedure(xcopy)
    '  *copies the contents of one dir to another recursively
    '        parameters(path1, path2)

    '        Private size, fArray, i, ret, hoo
    '  hoo = set("SAFETY")
    '  set safety off
    '  ret = False
    '        path1 = addback(path1)
    '        path2 = addback(path2)
    '        If directory(path1) Then
    '            If notdirectory(path2) Then
    '                mkdir(path2)
    '            End If
    '    copy file (path1 + "*.*") to (path2 + "*.*")
    '            adir(fArray, path1 + "*.*", "D")
    '            For i = 1 To alen(fArray, 1)
    '      if "D" $ upper(fArray(i, 5])
    '        if left(fArray(i,1], 1) <> "."
    '          if not directory(path2 + fArray(i, 1])
    '            mkdir (path2 + fArray(i, 1])
    '                        End If
    '	      on error g_a_f = True
    '	      copy file (path1 + addback(fArray(i, 1]) + "*.*") to (path2 + addback(fArray(i, 1]) + "*.*")
    '	      on error do errhand with lineno()
    '                    End If
    '                End If
    '            Next
    '        End If
    '  set safety &hoo  


    '        proc(databrowsef)
    '        lparameters(ejx, dbfname, closedbf)
    '        If "" <> ejx Then
    '            If wexist("ppsmain") Then
    '                ppsCurWin = "ppsmain"
    '            Else
    '                ppsCurWin = "screen"
    '            End If
    '    define wind dbrow in wind &ppsCurWin font "MS Sans Serif", defasize*8/10 from 0,0 to wrows(),wcols() ;
    '    	noclose ;
    '  	  nofloat ;
    '  	  nogrow ;
    '	    nominimize ;
    '            nozoom()
    '    acti wind dbrow
    '    brow fields &ejx window dbrow title proper(alias())+"  -  Press (Ctrl-W] to save, (Ctrl-T] to delete, (Ctrl-Y] to add"
    '    rele wind dbrow
    '        End If
    '  if upper(dbfname)="SYSINFO" and not iconword
    '            wordpath = trim(sysinfo.wppath)
    '            dp = trimback(datapath)
    '    set path to "&dp;&progpath;&wordpath"
    '        End If
    '        If closedbf Then
    '    sele &dbfname
    '            use()
    '        End If

    '        proc(databrowse)
    '        local(keycmp)
    '  keycmp = set("keycomp")
    '  set keycomp to WINDOWS
    '  do form ppsdbrow noshow
    '            If ppsdbrow.gotone Then
    '                ppsdbrow.show(1)
    '            Else
    '                ppsdbrow.release()
    '            End If
    '  on key label F1 do help with program(), lineno(), varread()
    '            If type("m.menuoff") <> "U" Then
    '    m.menuoff=False
    '    m.noexit=False
    '            End If
    '            If type("Openclino") <> "U" Then
    '                If "" <> openclino Then
    '                    wc = seek(openclino, "CLIENTS", "CLIENTNO")
    '                End If
    '    =defmenu()
    '            End If
    '  set keycomp to &keycmp  
    '            Return

    'function tkindexof
    '        parameters(itm, lst, sep)
    '        Private iat, dx, ret
    '        ret = 0
    '        iat = at(itm, lst)
    '        If iat > 0 Then
    '            ret = 1
    '  do while at(sep,lst,ret)>0 and at(sep,lst,ret)<iat
    '                ret = ret + 1
    '                enddo()
    'endif
    '        Return ret

    'function firstcap
    '        parameters(sg)
    '        Return upper(subs(sg, 1, 1)) + subs(sg, 2)

    'function tone
    '        parameters(freq, dur)
    'return True

    'function fsrows
    '        Return _screen.viewportheight / fontmetric(1, _SCREEN.FONTNAME, _SCREEN.FONTSIzE)

    'function fscols
    '        Return _screen.viewportwidth / fontmetric(6, _SCREEN.FONTNAME, _SCREEN.FONTSIzE)

    'function repicture
    '        parameters(fromfile, tofile)
    '*if isfile(fromfile)
    '*  copy file (fromfile) to (tofile)
    '*else
    '*  copy file white.bmp to (tofile)
    '*endif
    '*clear resource (tofile)
    'append general pic from (picturfile) link
    '        Return ""

    'function recordata
    '        local(ret)
    '        If "" = trim(ttime) Then
    '            ret = ltrim(str(ranytime, 6)) + " time" + iif(ranytime = 1, "", "s") + " per " + ltrim(ranyper)
    '        Else
    '  ret= iif(rsunday,"Sunday ",'')+iif(rmonday,"Monday ",'')+iif(rtuesday,"Tuesday ",'')+iif(rwednesday,"Wednesday ",'')+iif(rthursday,"Thursday ",'')+iif(rfriday,"Friday ",'')+iif(rsaturday,"Saturday ",'')
    '        End If
    '        Return ret

    'function trainonly
    '        local(ret)
    '        If "" = trim(ttime) Then
    '            ret = ltrim(str(anytime, 6)) + " time" + iif(anytime = 1, "", "s") + " per " + ltrim(anyper)
    '        Else
    '  ret= iif(sundayandnotrsunday,"Sunday ",'')+iif(mondayandnotrmonday,"Monday ",'')+iif(tuesdayandnotrtuesday,"Tuesday ",'')+iif(wednesdayandnotrwednesday,"Wednesday ",'')+iif(thursdayandnotrthursday,"Thursday ",'')+iif(fridayandnotrfriday,"Friday ",'')+iif(saturdayandnotrsaturday,"Saturday ",'')
    '        End If
    '        Return ret

    'function saytrain1
    '        local(ret)
    'do case
    'case ranytime=0 and not ( (rsunday) or (rmonday) or (rtuesday) or (rwednesday) or (rthursday) or (rfriday) or (rsaturday) )
    '            ret = ""
    'case ""=trim(objno)
    '            ret = "Takes Place:"
    '            otherwise()
    '            ret = "Train and Record Data:"
    '            endcase()
    '            Return ret

    'function saytrain2
    '        local(ret)
    'do case
    'case anytime=0 and not ( (sundayandnotrsunday) or (mondayandnotrmonday) or (tuesdayandnotrtuesday) or (wednesdayandnotrwednesday) or (thursdayandnotrthursday) or (fridayandnotrfriday) or (saturdayandnotrsaturday) )
    '            ret = ""
    'case ""=trim(objno)
    '            ret = "Takes Place:"
    'case ""=trim(ttime)
    '            ret = "Train:"
    '            otherwise()
    '            ret = "Train Only:"
    '            endcase()
    '            Return ret

    'function recordon
    '        parameters(rodate)
    '        mmac = "r" + cdow(rodate)
    'return &mmac

    'function recordays
    'return iif(rsunday,"Sunday ",'')+iif(rmonday,"Monday ",'')+iif(rtuesday,"Tuesday ",'')+iif(rwednesday,"Wednesday ",'')+iif(rthursday,"Thursday ",'')+iif(rfriday,"Friday ",'')+iif(rsaturday,"Saturday ",'')

    'function trainonlys
    'return iif(sundayandnotrsunday,"Sunday ",'')+iif(mondayandnotrmonday,"Monday ",'')+iif(tuesdayandnotrtuesday,"Tuesday ",'')+iif(wednesdayandnotrwednesday,"Wednesday ",'')+iif(thursdayandnotrthursday,"Thursday ",'')+iif(fridayandnotrfriday,"Friday ",'')+iif(saturdayandnotrsaturday,"Saturday ",'')

    Public Function ihaveakeyset() As Boolean
        Dim ret As Boolean = True
        Dim makekeys As Boolean = True
        Dim putkeysinstafftable As Boolean = True
        Dim foundkey As Boolean = False
        Dim closeconnect As Boolean = False
        Dim oConnection As New OdbcConnection(strconn)
        getconn()
        Dim daStuff As New OdbcDataAdapter
        Dim dsStuff As New DataSet
        Dim StuffCmd As New OdbcCommand
        Dim tq As String = "select cryptopublickey from publickey where staff_key=" + userstafky.ToString.Trim
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "crypt")
        Catch ex As Exception
            MsgBox("Error: Unable to access publickey table where staff_key = " & userstafky.ToString.Trim & "; " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select publickey")
        End Try
        Dim pubkeylen As Integer = getpublickeybloblength()
        If pubkeylen <= 0 Then
            If dsStuff.Tables("crypt").Rows.Count < 1 Then 'oPublicKey.eof Then
                makekeys = True
            Else
                tq = "select multikeyok from sysinfo"
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "multikey")
                Catch ex As Exception
                    MsgBox("Error: Unable to access Sysinfo table - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Sysinfo")
                End Try
                If dsStuff.Tables("multikey").Rows.Count < 1 Then 'If oSysinfo.eof Then
                    MsgBox("The SYSInfo table contents have been deleted and must be restored from backup immediately", MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                Else
                    Dim mok As Boolean = dsStuff.Tables("multikey").Rows(0)(0) 'oSysInfo.fields("multikeyok").value
                    If mok Then
                        makekeys = True
                    Else
                        makekeys = False
                        putkeysinstafftable = False
                        ret = False
                    End If
                End If
            End If
        Else
            makekeys = False
            Dim pubkey As System.Array 'String = Space(pubkeylen)
            '*************************Dim ranok1 As Boolean = getpublickey(pubkey)
            Dim KeyRow As DataRow
            For Each KeyRow In dsStuff.Tables("crypt").Rows 'Do While Not oPublicKey.eof
                'if oPublicKey.fields("CRYPTOPUBLICKEY").value==binarystringtohex(pubkey)
                If KeyRow("CRYPTOPUBLICKEY") = binarystringtohex(pubkey) Then
                    foundkey = True
                End If
            Next
            If Not foundkey Then
                Dim mret As MsgBoxResult = MsgBox("An existing key has been found which was not created by PPSQL.  Do you wish to use this to sign your PPSQL documents?", MsgBoxStyle.Information + MsgBoxStyle.YesNo, "Existing Key Found")
                If mret = MsgBoxResult.No Then
                    putkeysinstafftable = False
                    ret = False
                End If
            Else
                putkeysinstafftable = False
            End If
        End If
        If makekeys Then
            Dim cryo As Object = CreateObject("cryptik4.cryptic4obj")
            Dim rv As Integer = 0
            rv = cryo.makeusercontainer()
            If rv = 0 Then
                MsgBox(cryo.errorlog, MsgBoxStyle.OkOnly)
                putkeysinstafftable = False
            Else
            End If
            cryo.clear()
            cryo.dispose()
            cryo = Nothing
            pubkeylen = getpublickeybloblength()
            If pubkeylen > 0 Then
                Dim pubkey As String = Space(pubkeylen)
                '****************Dim ranok1 As Boolean = getpublickey(pubkey)
            Else
                putkeysinstafftable = False
            End If
        End If
        If putkeysinstafftable Then
            Dim pkk As Integer = GetaKey("PUBLICKEY")
            'Dim inscmd As String = "INSERT PUBLICKEY (CRYPTOPUBLICKEY, MACHINE_NAME, NETUSER, STAFF_KEY, PUBKEY_KEY, CREATED, EXISTING) VALUES ('" + binarystringtohex(pubkey) + "', '" + subs(sys(0), 1, at("#", sys(0)) - 1) + "', '" + subs(sys(0), at("#", sys(0)) + 1) + "', " + userstafky.ToString.Trim
            'inscmd = inscmd + ", " + pkk.ToString.Trim + ", " + Now + ", " + IIf(makekeys, "0", "1") + ")"
            'Try
            '    StuffCmd.CommandText = inscmd
            '    daStuff.SelectCommand = StuffCmd
            '    daStuff.Fill(dsStuff, "inscmd")
            'Catch ex As Exception
            '    MsgBox("Error: Unable to insert publickey table where staff_key = " & userstafky.ToString.Trim & "; " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select publickey")
            'End Try
        End If
        dropconn(oConnection)
        Return ret
    End Function
    Public Function bin2hex(ByVal binstr As String) As String
        Dim vl As String
        vl = "0x"
        Dim zzz As Integer
        For zzz = 0 To binstr.Length - 1
            vl = vl & Hex(Asc(binstr.Chars(zzz)))
        Next
        Return vl

    End Function
    Public Function hextobinarystring(ByVal hexstr As String) As String
        ''parameters(hexstr)
        'Dim outstr, wc As String
        'Dim bytecount As Integer
        ''Declare Long hex2bin in nohibit.dll String, String, Long
        'bytecount = (hexstr.Length - 2) / 2
        ''outstr = Space(bytecount)
        'wc = hex2bin(hexstr, outstr, bytecount)
        'Return outstr
        MsgBox("Call was made to hextobinarystring", MsgBoxStyle.OkOnly)
    End Function

    Public Function binarystringtohex(ByRef binstr As System.Array) As String
        'parameters(binstr)
        'local(blen, outstr)
        Dim blen As Integer '= Len(binstr)
        Dim outstr As String = "0x" '+ Space(2 * blen)
        'Declare Long bin2hex in nohibit.dll String, String, Long
        'Dim wc As Integer = bin2hex(binstr, outstr, blen)
        If binstr Is Nothing Then
            outstr = "0x"
        Else
            Dim z As Integer
            For z = 0 To binstr.GetUpperBound(0)
                outstr = outstr + Hex(Asc(binstr(z)))
            Next
        End If
        'outstr = bin2hex(binstr)
        Return outstr
    End Function
    '*!*	function binarystringtohex
    '*!*	parameters binstr
    '*!*	local outstr,hinib,lonib,z
    '*!*	outstr="0x"
    '*!*	for z=1 to len(binstr)
    '*!*	  hinib=int(asc(subs(binstr,z,1))/16)
    '*!*	  if hinib>9
    '*!*	    hichar=chr(55+hinib)
    '*!*	  else
    '*!*	    hichar=chr(48+hinib)
    '*!*	  endif
    '*!*	  lonib=mod(asc(subs(binstr,z,1)),16)
    '*!*	  if lonib>9
    '*!*	    lochar=chr(55+lonib)
    '*!*	  else
    '*!*	    lochar=chr(48+lonib)
    '*!*	  endif
    '*!*	  outstr=outstr+hichar+lochar
    '*!*	next
    '*!*	return outstr
    '*!*	 

    '*!*	function hextobinarystring
    '*!*	parameters hexstr
    '*!*	local outstr,hinib,lonib,z
    '*!*	outstr=""
    '*!*	for z=1 to len(hexstr)/2-1
    '*!*	  hichar=upper(subs(hexstr,(2*z)+1,1))
    '*!*	  lochar=upper(subs(hexstr,(2*z)+2,1))
    '*!*	  if hichar>'9'
    '*!*	    hinib=asc(hichar)-55
    '*!*	  else
    '*!*	    hinib=asc(hichar)-48
    '*!*	  endif
    '*!*	  if lochar>'9'
    '*!*	    lonib=asc(lochar)-55
    '*!*	  else
    '*!*	    lonib=asc(lochar)-48
    '*!*	  endif
    '*!*	  outstr=outstr+chr((hinib*16)+lonib)  
    '*!*	next
    '*!*	return outstr

    'function appendfromquery
    '        parameters(dest_table, source_table, where_clause)
    '        local(wasconnected, newkey)
    'wasconnected=True
    'do getconn
    '            elog = ""
    '            oCols = createobject("ADODB.Recordset")
    '            oCols.ActiveConnection = oConnection
    '            qcol = "select col1.column_name from information_schema.columns as col1 join information_schema.columns as col2 on col1.table_name='" + trim(source_table) + "' and col2.table_name='" + trim(dest_table) + "' and col1.column_name=col2.column_name"
    '            oCols.Open(qcol, , 1, 3)
    '            tidex = ascan(tableinfo, upper(trim(dest_table)))
    'if tidex>0 and not oCols.eof
    '                tirow = asubscript(tableinfo, tidex, 1)
    '  keyname=tableinfo(tirow,2]
    '                newkey = getakey(dest_table)
    '                fnlist = ""
    '                Do While notoCols.eof
    '                    If "" <> fnlist Then
    '                        fnlist = fnlist + ", "
    '                    End If
    '                    fnlist = fnlist + oCols.fields("column_name").value
    '                    oCols.MoveNext()
    '                    enddo()
    '                    retval = "INSERT " + dest_table + " (" + fnlist + ") SELECT " + fnlist + " FROM " + source_table + " WHERE " + where_clause
    'else
    '                    retval = ""
    'endif
    '            oCols.close()
    '            oCols = ""
    '            rele(oCols)
    'do dropconn
    '                Return retval
    Public Sub SetEpoch()


        'func(setepoch)
        'local(wascon, eyear, upd)
        'dim wascon as boolean = True
        'do getconn
        'oEpoch = createobject("ADODB.Recordset")
        'oEpoch.ActiveConnection = oConnection
        'oEpoch.Open("select epochyear from sysinfo", , 1, 3)
        Dim daEpoch As New OdbcDataAdapter
        Dim dsEpoch As New DataSet
        Dim EpochCmd As New OdbcCommand
        Dim EpochConnection As New OdbcConnection(strconn)
        Try
            EpochConnection.Open()
            EpochCmd = EpochConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim tq As String = "select epochyear from sysinfo"
        Try
            EpochCmd.CommandText = tq
            daEpoch.SelectCommand = EpochCmd
            daEpoch.Fill(dsEpoch, "epoch")
        Catch ex As Exception
            MsgBox("Error: Unable to access SysInfo table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SysInfo")
        End Try
        '  IF oEpoch.fields("epochyear").value<YEAR(DATE()-(90*365.2425))
        If dsEpoch.Tables(0).Rows(0)(0) < DatePart(DateInterval.Year, DateAdd(DateInterval.Day, -1 * (90 * 365.2425), Now)) Then
            Dim eyear As Integer = DatePart(DateInterval.Year, DateAdd(DateInterval.Day, -1 * (90 * 365.2425), Now))
            MsgBox("PPS requires that the 100 year period in which two digit dates are assumed to fall must begin between 80 and 90 years ago.  Since the date is " + Now.ToString.Trim + " we are adjusting the Agency Setting for that 100 year period to begin in " + eyear.ToString.Trim + ".")    'cdow(date())+", "+cmon(date())+" "+ltrim(str(day(date()),2))+", "+ltrim(str(year(date()),4))+" we are adjusting the Agency Setting for that 100 year period to begin in "+eyear.tostring.trim + ".")    'ltrim(str(YEAR(DATE()-(90*365.2425)),4))+".")
            '    eyear=YEAR(DATE()-(90*365.2425))
            Dim upd As String = "update sysinfo set epochyear=" + eyear.ToString.Trim
            '                        upd = upd + ltrim(str(eyear))
            '                        oConnection.execute(upd)
            Dim oConnection As New OdbcConnection(strconn)
            Dim oAdapt As New OdbcCommand(upd, oConnection)
            'oAdapt.Transaction = oTrans
            Try
                oAdapt.ExecuteNonQuery()
                dsEpoch.Clear()
                dsEpoch.Dispose()
                dsEpoch = Nothing
                dropconn(oConnection)
            Catch ex As Exception
                MsgBox("Unable to update epochyear in SysInfo" + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Update SysInfo")
            End Try
        End If
        '  IF oEpoch.fields("epochyear").value>YEAR(DATE()-(80*365.2425))
        If dsEpoch.Tables(0).Rows(0)(0) > DatePart(DateInterval.Year, DateAdd(DateInterval.Day, -1 * (80 * 365.2425), Now)) Then
            Dim eyear As Integer = DatePart(DateInterval.Year, DateAdd(DateInterval.Day, -1 * (80 * 365.2425), Now))
            MsgBox("PPS requires that the 100 year period in which two digit dates are assumed to fall must begin between 80 and 90 years ago.  Since the date is " + Now.ToString.Trim + " we are adjusting the Agency Setting for that 100 year period to begin in " + eyear.ToString.Trim + ".") 'ltrim(str(YEAR(DATE()-(80*365.2425)),4))+".")
            '    eyear=YEAR(DATE()-(80*365.2425))
            Dim upd As String = "update sysinfo set epochyear=" + eyear.ToString.Trim
            '                        upd = upd + ltrim(str(eyear))
            '                        oConnection.execute(upd)
            Dim oConnection As New OdbcConnection(strconn)
            Dim oAdapt As New OdbcCommand(upd, oConnection)
            'oAdapt.Transaction = oTrans
            Try
                oAdapt.ExecuteNonQuery()
                dsEpoch.Clear()
                dsEpoch.Dispose()
                dsEpoch = Nothing
                dropconn(oConnection)
            Catch ex As Exception
                MsgBox("Unable to update epochyear in SysInfo" + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Update SysInfo")
            End Try
        End If
        '                    oEpoch.Open("select epochyear from sysinfo", , 1, 3)
        'set century to (int(oEpoch.fields("epochyear").value/100)) rollover (mod(oEpoch.fields("epochyear").value,100))
        '                    oEpoch.close()
        '                    oEpoch = ""
        '                    rele(oEpoch)
    End Sub

    'Function FindSystemDSN
    '*
    '        lparameter(tcDSN)
    '*--
    '*--	Parameter tcDSN is the name of the user DSN to find
    '*--	
    '        If vartype(tcDSN) <> "C" Or empty(tcDSN) Then
    '	return False
    '        End If
    '        tcDSN = alltrim(upper(tcDSN))

    'local array laVals(1,2]

    '        lcRegSubKey = "Software\ODBC\ODBC.INI\" + tcDSN
    '        lcRegHKey = HKEY_LOCAL_MACHINE
    'lnVals=GetEnumValues(@laVals, lcRegHKey, lcRegSubKey)

    '        If lnVals < 1 Then
    '	return False
    '        End If
    'return True
    '        ENDPROC()


    'FUNCTION GetEnumValues
    '        LPARAMETERS(taValues, tnHKey, tcSubKey)
    '        LOCAL(x, lcKey)

    '        lcKey = "x"
    '        x = 0
    '        Do While !EMPTY(lcKey) Or ISNULL(lcKey)
    '            lnType = 0
    ' lcKey=EnumValue(tnHKey,tcSubKey,x,@lnType)

    '            If ISNULL(lcKey) Or EMPTY(lcKey) Then
    '    EXIT
    '            End If

    '            x = x + 1
    ' DIMENSION  taValues(x,2]

    ' DO CASE 
    '   CASE lnType=REG_Sz OR lnType=REG_BINARY OR lnType=REG_NONE
    '                lcValue = ReadRegistryString(tnHKey, tcSubKey, lcKey)
    '     taValues(x,1]=lcKey
    '     taValues(x,2]=lcValue
    '   CASE lnType=REG_DWORD
    '                lnValue = ReadRegistryInt(tnHKey, tcSubKey, lcKey)
    '     taValues(x,1]=lcKey
    '     taValues(x,2]=lnValue
    '                OTHERWISE()
    '     taValues(x,1]=lcKey
    '     taValues(x,2]=""
    '                ENDCASE()
    '                ENDDO()

    '                Return x
    '                ENDFUNC()
    '* GetEnumValues

    '************************************************************************
    '* Registry :: GetEnumKeys
    '*********************************
    '***  Function: Returns an array of all subkeys for a given key
    '***            NOTE: This function does not return Value Keys only
    '***                  Tree Keys!!!!
    '***      Pass: @taKeys  -   An array that gets filled with key names
    '***            tnHKEY   -   Root Key
    '***            tcSubkey -   Subkey to enumerate for
    '***    Return: Number of keys or 0
    '************************************************************************
    'FUNCTION GetEnumKeys
    '        LPARAMETERS(taKeys, tnHKey, tcSubKey)
    '        LOCAL(x, lcKey)

    '        lcKey = "x"
    '        x = 0
    '        Do While !EMPTY(lcKey) Or ISNULL(lcKey)
    '            lnType = 0
    '            lcKey = EnumKey(tnHKey, tcSubKey, x)

    '            If ISNULL(lcKey) Or EMPTY(lcKey) Then
    '    EXIT
    '            End If

    '            x = x + 1
    ' DIMENSION  taKeys(x]
    '            taKeys((x] = lcKey)
    '            ENDDO()

    '            Return x
    '            ENDFUNC()
    '* GetEnumKeys

    '            PROCEDURE(EnumKey)
    '            LPARAMETERS(tnHKey, tcSubKey, tnIndex)
    '            LOCAL(lcSubKey, lcReturn, lnResult, lcDataBuffer)

    '            lnRegHandle = 0

    '*** Open the registry key
    'lnResult=RegOpenKey(tnHKey,tcSubKey,@lnRegHandle)
    'IF lnResult#ERROR_SUCCESS
    '   *** Not Found
    '   RETURN .NULL.
    '            End If

    'DECLARE Integer RegEnumKey ;
    '  IN WIN32API ;
    '  INTEGER nHKey, ;
    '  INTEGER nIndex, ;
    '  STRING @cSubkey, ;  
    '  INTEGER nSize

    '            lcDataBuffer = SPACE(MAX_INI_BUFFERSIzE)
    '            lnSize = MAX_INI_BUFFERSIzE
    'lnReturn=RegENumKey(lnRegHandle, tnIndex, @lcDataBuffer, lnSize)

    '=RegCloseKey(lnRegHandle)

    'IF lnResult#ERROR_SUCCESS 
    '   *** Not Found
    '   RETURN .NULL.
    '            End If

    '            Return TRIM(CHRTRAN(lcDataBuffer, CHR(0), ""))
    '            ENDFUNC()
    '* EnumRegistryKey

    '************************************************************************
    '* Registry :: EnumValue
    '*********************************
    '***  Function: Returns the name of a registry Value key. Note the actual
    '***            Value is not returned but just the key. This is done
    '***            so you can check the type first and use the appropriate
    '***            ReadRegistryX method. The type is returned by ref in the
    '***            last parameter.
    '***    Assume: 
    '***      Pass: tnHKey   -   HKEY value
    '***            tcSubkey -   The key to enumerate valuekeys for
    '***            tnIndex  -   Index of key to work on
    '***            @tnType  -   Used to pass back the type of the value
    '***    Return: String of ValueKey or .NULL.
    '************************************************************************
    'FUNCTION EnumValue
    '        LPARAMETERS(tnHKey, tcSubKey, tnIndex, tnType)
    '        LOCAL(lcSubKey, lcReturn, lnResult, lcDataBuffer)

    '        tnType = IIF(type("tnType") = "N", tnType, 0)

    '        lnRegHandle = 0

    '*** Open the registry key
    'lnResult=RegOpenKey(tnHKey,tcSubKey,@lnRegHandle)
    'IF lnResult#ERROR_SUCCESS
    '   *** Not Found
    '   RETURN .NULL.
    '        End If

    '*** Need to define here specifically for Return Type
    '*** for lpdData parameter or VFP will choke.
    '*** Here it's STRING.
    'DECLARE INTEGER RegEnumValue ;
    '        IN Win32API ;
    '        INTEGER nHKey,;
    '        INTEGER nIndex,;
    '        STRING @lpszValueName,;
    '        INTEGER @lpdwSize,;
    '        INTEGER dwReserved,;
    '        INTEGER @lpdwType,;
    '        STRING @lpbData,;
    '        INTEGER @lpcbData


    '        tcSubkey = SPACE(MAX_INI_BUFFERSIzE)
    '        tcValue = SPACE(MAX_INI_BUFFERSIzE)
    '        lnSize = MAX_INI_BUFFERSIzE
    '        lnValSize = MAX_INI_BUFFERSIzE

    'lnReturn=RegEnumValue(lnRegHandle, tnIndex, @tcSubkey,@lnValSize, 0, @tnType, @tcValue, @lnSize)

    '=RegCloseKey(lnRegHandle)

    'IF lnResult#ERROR_SUCCESS 
    '   *** Not Found
    '   RETURN .NULL.
    '        End If

    '        Return TRIM(CHRTRAN(tcSubKey, CHR(0), ""))
    '        ENDFUNC()
    '* EnumRegValue

    'FUNCTION ReadRegistryString
    '        LPARAMETERS(tnHKey, tcSubkey, tcEntry)
    '        LOCAL(lnRegHandle, lnResult, lnSize, lcDataBuffer, tnType)

    '        tnHKey = IIF(type("tnHKey") = "N", tnHKey, HKEY_LOCAL_MACHINE)

    '        lnRegHandle = 0

    '*** Open the registry key
    'lnResult=RegOpenKey(tnHKey,tcSubKey,@lnRegHandle)
    'IF lnResult#ERROR_SUCCESS
    '   RETURN .NULL.
    '        End If

    '*** Need to define here specifically for Return Type
    '*** for lpdData parameter or VFP will choke.
    '*** Here it's STRING.
    'DECLARE INTEGER RegQueryValueEx ;
    '        IN Win32API AS RegQueryString;
    '        INTEGER nHKey,;
    '        STRING lpszValueName,;
    '        INTEGER dwReserved,;
    '        INTEGER @lpdwType,;
    '        STRING @lpbData,;
    '        INTEGER @lpcbData

    '*** Return buffer to receive value
    '        lcDataBuffer = space(MAX_INI_BUFFERSIzE)
    '        lnSize = LEN(lcDataBuffer)
    '        lnType = 0

    'lnResult=RegQueryString(lnRegHandle,tcEntry,0,@lnType,;
    '                         @lcDataBuffer,@lnSize)

    '=RegCloseKey(lnRegHandle)

    'IF lnResult#ERROR_SUCCESS 
    '   RETURN .NULL.
    '        End If

    '        If lnSize < 2 Then
    '            Return ""
    '        End If

    '*** Return string based on length returned
    '        Return SUBSTR(lcDataBuffer, 1, lnSize - 1)
    '        ENDPROC()
    '* ReadRegistryString


    '************************************************************************
    '* Registry :: ReadRegistryInt
    '*********************************
    '***  Function: Reads an integer (DWORD) or short (4 byte or less) binary
    '***            value from the registry.
    '***      Pass: tnHKEY    -  HKEY value (in CGIServ.h)
    '***            tcSubkey  -  The Registry subkey value
    '***            tcEntry   -  The actual Key to retrieve
    '***    Return: Registry String or .NULL. on error
    '************************************************************************
    'FUNCTION ReadRegistryInt
    '        LPARAMETERS(tnHKey, tcSubkey, tcEntry)
    '        LOCAL(lnRegHandle, lnResult, lnSize, lcDataBuffer, tnType)

    '        tnHKey = IIF(type("tnHKey") = "N", tnHKey, HKEY_LOCAL_MACHINE)

    '        lnRegHandle = 0

    'lnResult=RegOpenKey(tnHKey,tcSubKey,@lnRegHandle)
    'IF lnResult#ERROR_SUCCESS
    '   RETURN .NULL.
    '        End If

    '*** Need to define here specifically for Return Type
    '*** for lpdData parameter or VFP will choke. 
    '*** Here's it's an INTEGER
    'DECLARE INTEGER RegQueryValueEx ;
    '        IN Win32API AS RegQueryInt;
    '        INTEGER nHKey,;
    '        STRING lpszValueName,;
    '        INTEGER dwReserved,;
    '        Integer @lpdwType,;
    '        INTEGER @lpbData,;
    '        INTEGER @lpcbData

    '        lnDataBuffer = 0
    '        lnSize = 4
    '       lnResult=RegQueryInt(lnRegHandle,tcEntry,0,@tnType,;
    '                            @lnDataBuffer,@lnSize)
    '=RegCloseKey(lnRegHandle)

    'IF lnResult#ERROR_SUCCESS
    '   RETURN .NULL.
    '        End If

    '        Return lnDataBuffer
    '* EOP RegQueryInt

    '        procedure(bailpps)
    '        _screen.BackColor = rgb(244, 230, 255)
    '    on error gaff=False
    '    bailedpps=True
    '    _screen.autologoff.enabled=False
    '    *on error gaff=False
    '    set sysmenu to default
    '        clear(events)
    '        If wexist("print preview") Then
    '      release window "print preview"
    '        End If
    '        If wexist("Destination:") Then
    '      RELEASE WINDOW "Destination:"
    '        End If
    '        If wexist("Destination :") Then
    '      RELEASE WINDOW "Destination :"
    '        End If
    '        If wexist("Report Designer") Then
    '      RELEASE WINDOW "Report Designer"
    '        End If
    '        If wexist("SCROLLER.TXT") Then
    '      RELEASE WINDOW SCROLLER.TXT
    '        End If
    '        If wexist("no records found") Then
    '      hide window "no records found"
    '        End If
    '        If wexist("Print Another?") Then
    '      hide window "Print Another?"
    '        End If
    '        If wexist("print preview") Then
    '      hide window "print preview"
    '        End If
    '        If wexist("Destination:") Then
    '      hide WINDOW "Destination:"
    '        End If
    '        If wexist("Destination :") Then
    '      hide WINDOW "Destination :"
    '        End If
    '        If wexist("Report Designer") Then
    '      hide WINDOW "Report Designer"
    '        End If
    '        If wexist("SCROLLER.TXT") Then
    '      hide WINDOW "SCROLLER.TXT"
    '        End If
    '        release(windows)
    '    *keyboard '{esc}'
    '    *wait window timeout 1
    '    *for z=_screen.formcount to 1 step -1
    '        For z = 1 To _screen.formcount
    '            premid = 0
    '            If seconds() + 2 + 0.2 > 86400 Then
    '                premid = 86400 - seconds()
    '            End If
    '            Do While seconds() > 86400 - (2 + 0.2)
    '                enddo()
    '                stt = seconds()
    '                Do While seconds() - stt < 2 - premid
    '                    enddo()
    '      *if type("_screen.forms("+ltrim(str(z))+"].FormCancel")="O"
    '                    If type("_screen.forms(1].FormCancel") = "O" Then
    '        _screen.Forms(1].FormCancel.Click
    '                    Else
    '        _screen.Forms(1].release
    '                    End If
    '    next    
    '*!*	    do while type("_screen.ActiveForm")="O"
    '*!*	      if type("_screen.ActiveForm.FormCancel")="O"
    '*!*	        _screen.ActiveForm.FormCancel.Click
    '*!*	      else
    '*!*	        _screen.ActiveForm.release
    '*!*	      endif
    '*!*	    enddo
    '        premid = 0
    '        If seconds() + 2 + 0.2 > 86400 Then
    '            premid = 86400 - seconds()
    '        End If
    '        Do While seconds() > 86400 - (2 + 0.2)
    '            enddo()
    '            stt = seconds()
    '            Do While seconds() - stt < 2 - premid
    '                enddo()
    '                If type("dacliwind") = "O" Then
    '                    If notisnull(dacliwind) Then
    '                        dacliwind.release()
    '                    End If
    '                    dacliwind = ""
    '                End If
    '                userpass = ""
    '                release(windows)
    '    *do relogin in pps
    '    *_screen.autologoff.enabled=True
    '    *on shutdown clear events
    '    _screen.autologoff.enabled=False
    '                clear(events)
    '    on shutdown
    '                quit()
    '*!*	    _screen.autologoff.interval=1000
    '*!*	    _screen.autologoff.enabled=True


    'function vdialog
    '        parameters(t, l, b, r, msg, chl)
    '        Private optray, numopts, diasave, retval, maxlen, indent, spoint, rackwide, numbut, z, toplen, wasdevi
    '        retval = 1
    '        wasdevi = sys(101)
    'define window dialogg;
    '  from t*.75,l*1.3375 to b*.75,r*1.3375 ;
    '  NOCLOSE ;
    '  NOFLOAT ;
    '  NOGROW ;
    '  NOMINIMIzE ;
    '  NOzOOM ;
    '  panel  ;
    '  font defafont , defasize ;
    '        style("B")
    'activate window dialogg
    'm.menuoff=True
    'm.noexit=True
    '        If len(msg) < 256 Then
    '  set readborder off
    '  @ .75,2 say msg size wrows()-4, wcols()-4
    '  set readborder on
    '        Else
    '  set readborder off
    '  @ .75,2 edit msg size wrows()-4, wcols()-4 disable color (decolor)
    '  set readborder on
    '        End If
    '        tw = wcol()
    'numbut=numtoken(chl,';')
    '        toplen = 0
    '        For z = 1 To numbut
    '  toplen=max( toplen,txtwidth(token(chl,z,';'),"Arial",10,"B") )
    '        Next
    '        toplen = max(toplen + 3, 10)
    '        rackwide = (numbut * toplen) + ((numbut - 1) * 2)
    '        spoint = (wcols() - toplen) / 2
    '@ wrows()-((2*numbut)+.5), spoint get retval picture "@*VT " + chl SIzE 1.8,toplen,.1
    'set readborder off
    'READ CYCLE modal
    'set readborder on
    'release wind dialogg
    'm.menuoff=False
    'm.noexit=False
    '        Return retval

    'function token
    '        parameters(lst, itm, chr)
    '        Private ret, chr
    '        ret = lst
    '        If itm = 0 Then
    '  ret=''
    '        Else
    '            If itm = 1 Then
    '                If at(chr, lst) > 0 Then
    '                    ret = subs(ret, 1, at(chr, ret) - 1)
    '                Else
    '                    ret = lst
    '                End If
    '            Else
    '                If at(chr, lst, itm - 1) > 0 Then
    '                    ret = subs(ret, at(chr, ret, itm - 1) + len(chr))
    '                    If at(chr, ret) > 0 Then
    '                        ret = subs(ret, 1, at(chr, ret) - 1)
    '                    End If
    '                Else
    '      ret=''
    '                End If
    '            End If
    '        End If
    '        Return ret

    'function instoken
    '        parameters(lst, itm, nu, chr)
    '        Private ret, tat, nt
    '        nt = numtoken(lst, chr)
    '        If nt = 0 Then
    '            ret = nu
    '        Else
    '            If itm = 1 Then
    '                ret = nu + chr + lst
    '            Else
    '                If itm > nt Then
    '                    ret = lst + chr + nu
    '                Else
    '                    tat = at(chr, lst, itm - 1)
    '                    ret = subs(lst, 1, tat - 1) + chr + nu + subs(lst, tat)
    '                End If
    '            End If
    '        End If
    '        Return ret

    'function deltoken
    '        parameters(lst, itm, chr)
    '        Private ret, tat, tat2, lln
    '        lln = len(lst)
    '        ret = lst
    'if lln>0 and itm>0
    '            If itm > 1 Then
    '                tat = at(chr, lst, itm - 1)
    '            Else
    '                tat = 1
    '            End If
    '            tat2 = at(chr, lst, itm)
    '            If tat2 = 0 Then
    '                tat2 = lln + 1
    '            End If
    '            ret = subs(lst, 1, tat - 1)
    '  if tat2<=lln and itm>1
    '                ret = ret + chr
    '            End If
    '            If tat2 < lln Then
    '                ret = ret + subs(lst, tat2 + 1)
    '            End If
    '        End If
    '        Return ret

    'function numtoken
    '        parameters(lst, chr)
    '        Private ret, wk
    '        wk = lst
    'ret=iif(''=trim(lst),0,1)
    '        Do While at(chr, wk) > 0
    '            wk = subs(wk, at(chr, wk) + len(chr))
    '            ret = ret + 1
    '            enddo()
    '            Return ret

    'function gotolib
    '        trainobjform.activate()
    '        Return 1

    'function getsignaturelength2
    'declare integer CryptAcquireContext in win32api integer @a, integer b, string c, integer d, integer e
    'declare integer CryptAcquireContext in win32api integer @a, string @b, string c, integer d, integer e
    'declare integer CryptCreateHash in win32api integer a, integer b, integer c, integer d, integer @e
    'declare integer CryptGetUserKey in win32api integer a, integer b, integer @c
    'declare integer CryptGenKey in win32api integer a, integer b, integer c, integer @d
    'declare integer CryptHashData in win32api integer a, string b, integer c, integer d
    'declare integer CryptSignHash in win32api integer a, integer b, integer c, integer d, integer e, integer @f
    'declare integer CryptSignHash in win32api integer a, integer b, integer c, integer d, string @e, integer @f
    'declare integer CryptDestroyHash in win32api integer
    'declare integer CryptReleaseContext in win32api integer, integer
    'declare integer GetLastError in win32api 
    '*#define ALG_CLASS_HASH                  (4 << 13)
    '*#define ALG_TYPE_ANY                    (0)
    '*#define ALG_SID_MD5                     3
    '*#define ALG_SID_SHA                     4
    '* #define CALG_SHA				(ALG_CLASS_HASH | ALG_TYPE_ANY | ALG_SID_SHA)

    '        hprov = 0
    '        hhash = 0
    '        hkey = 0
    '        MS_DEF_PROV = "Microsoft Base Cryptographic Provider v1.0"
    '        PROV_RSA_FULL = 1
    '        CRYPT_NEWKEYSET = 8
    'CALG_SHA=(2**15)+0+4
    'CALG_MD5=(2**15)+0+3
    '        AT_KEYEXCHANGE = 1
    '        AT_SIGNATURE = 2
    '        sig_length = 0
    'bres=CryptAcquireContext(@hProv,0,MS_DEF_PROV,PROV_RSA_FULL,0)
    '        If bres = 0 Then
    '            whynot = getlasterror()
    '            If whynot = -2146893802 Then
    '    bres=CryptAcquireContext(@hProv,0,MS_DEF_PROV,PROV_RSA_FULL,CRYPT_NEWKEYSET)
    '                If bres = 0 Then
    '                    timedmessage("CryptAcquireContext Error: " + STR(getlasterror(), 19))
    '                End If
    '            Else
    '                timedmessage("CryptAcquireContext Error: " + STR(getlasterror(), 19))
    '            End If
    '        End If
    '        If bres <> 0 Then
    '  bres6=CryptGetUserKey(hProv,AT_SIGNATURE,@hKey)
    '            If bres6 = 0 Then
    '    if GetLastError()=-2146893811 &&0x8009000D
    '      bres7=CryptGenKey(hProv,AT_SIGNATURE,0,@hKey)
    '                    If bres7 = 0 Then
    '                        timedmessage("CryptGenKey Error: " + STR(getlasterror(), 19))
    '                    End If
    '                Else
    '                    timedmessage("CryptGetUserKey Error: " + STR(getlasterror(), 19))
    '                End If
    '            End If
    '  bres8=CryptGetUserKey(hProv,AT_KEYEXCHANGE,@hKey)
    '            If bres8 = 0 Then
    '    if GetLastError()=-2146893811 &&0x8009000D
    '      bres9=CryptGenKey(hProv,AT_KEYEXCHANGE,0,@hKey)
    '                    If bres9 = 0 Then
    '                        timedmessage("CryptGenKey Error: " + STR(getlasterror(), 19))
    '                    End If
    '                Else
    '                    timedmessage("CryptGetUserKey Error: " + STR(getlasterror(), 19))
    '                End If
    '            End If
    '  bres2=CryptCreateHash(hProv,CALG_MD5,0,0,@hHash)
    '  if (bres2==0)
    '                timedmessage("CryptCreateHash error " + transform(GetLastError(), "999999999999999"))
    '            End If
    '            tststr = "test string" + chr(0)
    '            bres3 = CryptHashData(hHash, tststr, 12, 0)
    '  if (bres3==0)
    '                timedmessage("CryptHashData error " + transform(GetLastError(), "999999999999999"))
    '            End If
    '  bres4=CryptSignHash(hHash, AT_SIGNATURE, 0, 0, 0, @sig_length)
    '  if (bres4==0)
    '                timedmessage("CryptSignHash error" + transform(GetLastError(), "999999999999999"))
    '            End If
    '            If (hHash <> 0) Then
    '                CryptDestroyHash(hHash)
    '            End If
    '            CryptReleaseContext(hProv, 0)
    '        End If
    '        Return sig_length

    'function signdocument2
    '        parameters(savename)
    'declare integer CryptAcquireContext in win32api integer @a, integer b, string c, integer d, integer e
    'declare integer CryptAcquireContext in win32api integer @a, string @b, string c, integer d, integer e
    'declare integer CryptCreateHash in win32api integer a, integer b, integer c, integer d, integer @e
    'declare integer CryptGetUserKey in win32api integer a, integer b, integer @c
    'declare integer CryptGenKey in win32api integer a, integer b, integer c, integer @d
    'declare integer CryptHashData in win32api integer a, string b, integer c, integer d
    'declare integer CryptSignHash in win32api integer a, integer b, integer c, integer d, integer e, integer @f
    'declare integer CryptSignHash in win32api integer a, integer b, integer c, integer d, string @e, integer @f
    'declare integer CryptDestroyHash in win32api integer
    'declare integer CryptReleaseContext in win32api integer, integer
    'declare integer GetLastError in win32api 
    '*#define ALG_CLASS_HASH                  (4 << 13)
    '*#define ALG_TYPE_ANY                    (0)
    '*#define ALG_SID_MD5                     3
    '*#define ALG_SID_SHA                     4
    '* #define CALG_SHA				(ALG_CLASS_HASH | ALG_TYPE_ANY | ALG_SID_SHA)
    '        filetosign = filetostr(savename)
    '        filelen = len(filetosign)
    '*!*	if vartype(sigtobe)<>"C"
    '*!*	  sigtobe=space(getsignaturelength2())
    '*!*	endif
    '        hprov = 0
    '        hhash = 0
    '        hkey = 0
    '        MS_DEF_PROV = "Microsoft Base Cryptographic Provider v1.0"
    '        PROV_RSA_FULL = 1
    '        CRYPT_NEWKEYSET = 8
    'CALG_SHA=(2**15)+0+4
    'CALG_MD5=(2**15)+0+3
    '        AT_KEYEXCHANGE = 1
    '        AT_SIGNATURE = 2
    'bres=CryptAcquireContext(@hProv,0,MS_DEF_PROV,PROV_RSA_FULL,0)
    '        If bres = 0 Then
    '            whynot = getlasterror()
    '            If whynot = -2146893802 Then
    '    bres=CryptAcquireContext(@hProv,0,MS_DEF_PROV,PROV_RSA_FULL,CRYPT_NEWKEYSET)
    '                If bres = 0 Then
    '                    timedmessage("CryptAcquireContext Error: " + STR(getlasterror(), 19))
    '                End If
    '            Else
    '                timedmessage("CryptAcquireContext Error: " + STR(getlasterror(), 19))
    '            End If
    '        End If
    '        If bres <> 0 Then
    '  bres6=CryptGetUserKey(hProv,AT_SIGNATURE,@hKey)
    '            If bres6 = 0 Then
    '    if GetLastError()=-2146893811 &&0x8009000D
    '      bres7=CryptGenKey(hProv,AT_SIGNATURE,0,@hKey)
    '                    If bres7 = 0 Then
    '                        timedmessage("CryptGenKey Error: " + STR(getlasterror(), 19))
    '                    End If
    '                Else
    '                    timedmessage("CryptGetUserKey Error: " + STR(getlasterror(), 19))
    '                End If
    '            End If
    '  bres8=CryptGetUserKey(hProv,AT_KEYEXCHANGE,@hKey)
    '            If bres8 = 0 Then
    '    if GetLastError()=-2146893811 &&0x8009000D
    '      bres9=CryptGenKey(hProv,AT_KEYEXCHANGE,0,@hKey)
    '                    If bres9 = 0 Then
    '                        timedmessage("CryptGenKey Error: " + STR(getlasterror(), 19))
    '                    End If
    '                Else
    '                    timedmessage("CryptGetUserKey Error: " + STR(getlasterror(), 19))
    '                End If
    '            End If
    '  bres2=CryptCreateHash(hProv,CALG_MD5,0,0,@hHash)
    '  if (bres2==0)
    '                timedmessage("CryptCreateHash error " + transform(GetLastError(), "999999999999999"))
    '            End If
    '            bres3 = CryptHashData(hHash, filetosign, filelen, 0)
    '  if (bres3==0)
    '                timedmessage("CryptHashData error " + transform(GetLastError(), "999999999999999"))
    '            End If
    '            sig_length = 0
    '  bres4=CryptSignHash(hHash, AT_SIGNATURE, 0, 0, 0, @sig_length)
    '  if (bres4==0)
    '                timedmessage("CryptSignHash error" + transform(GetLastError(), "999999999999999"))
    '            End If
    '            sigtobe = space(sig_length)
    '  bres4=CryptSignHash(hHash, AT_SIGNATURE, 0, 0, @sigtobe, @sig_length)
    '  if (bres4==0)
    '                timedmessage("CryptSignHash error" + transform(GetLastError(), "999999999999999"))
    '            End If
    '            If (hHash <> 0) Then
    '                CryptDestroyHash(hHash)
    '            End If
    '            CryptReleaseContext(hProv, 0)
    '        End If
    '        Return sigtobe

    'function killreposcr
    '        reportform.formcancel.click()
    'return False

    'function isduplexing
    'if vartype(devprinname)<>"C" or ""=devprinname
    '            If PRTINFO(10) = 3 Then
    '    RETURN True
    '            Else
    '    return False
    '            End If
    '        Else
    '            If PRTINFO(10, devprinname) = 3 Then
    '    RETURN True
    '            Else
    '    return False
    '            End If
    '        End If

    'function defaultprinter
    'return set("PRINTER",2)
    '*!*	if val(os(3))>=4
    '*!*	  declare integer GetDefaultPrinter in winspool.drv string @ps, long @pln
    '*!*	  pnlen=0
    '*!*	  wc=GetDefaultPrinter(NULL,@pnlen)
    '*!*	  retval=space(pnlen)
    '*!*	  wc=GetDefaultPrinter(@retval,pnlen)
    '*!*	  retval=trim(retval)
    '*!*	  if asc(right(retval,1))=0
    '*!*	    retval=subs(retval,1,len(retval)-1)
    '*!*	  endif
    '*!*	else
    '*!*	  retval=""
    '*!*	endif
    '*!*	return retval

    'function xmlprep
    '        parameters(textin)
    '        textin = strtran(textin, "<", "&lt;")
    '        textin = strtran(textin, ">", "&gt;")
    '        textin = strtran(textin, "&", "&amp;")
    '        textin = trim(ltrim(textin))
    'do while at('  ',textin)>0
    '  textin=strtran(textin,'  ',' ')
    '            enddo()
    '            Return textin

    '*!*	function xmlprep
    '*!*	parameters textin
    '*!*	Declare Integer InternetCanonicalizeUrl In WinInet.DLL ;
    '*!*	   String @ cUrlToDecode ;
    '*!*	 , String @ cResultsBuffer ;
    '*!*	 , Integer @ iBufferLength ;
    '*!*	 , Integer iFlags
    '*!*	Declare Integer GetLastError In Win32Api
    '*!*	iBufferLength = Len( textin )
    '*!*	cResultsBuffer = Space( 256 ) + Chr(0)
    '*!*	cUrlToencode = textin + Chr(0)
    '*!*	iBufferLength = iBufferLength + 1
    '*!*	iResult = InternetCanonicalizeUrl( ;
    '*!*	            @cUrlToencode ;
    '*!*	          , @cResultsBuffer ;
    '*!*	          , @iBufferLength ;
    '*!*	          , 0)
    '*!*	rebuff=subs(cResultsBuffer,1,iBufferLength)
    '*!*	return rebuff

    'function InchesToPoints
    '        lparameters(pInches)
    'if vartype(pInches)<>"N" or (pInches < 0)
    '            Return 0
    '        Else
    '            Return round(72 * pInches, 0)
    '        End If

    '* Alternative to VBasic function
    'function CmToPoints
    '        lparameters(pCms)
    'if vartype(pCms)<>"N" or (pCms < 0)
    '            Return 0
    '        Else
    '            Return round((72.0 / 2.54) * pCms, 0)
    '        End If

    '* Alternative to VBasic function
    'function MmToPoints
    '        lparameters(pMms)
    'if vartype(pMms)<>"N" or (pMms < 0)
    '            Return 0
    '        Else
    '            Return round((72.0 / 25.4) * pMms, 0)
    '        End If

    'function currentdomainuserarray
    '        parameters(rayname)
    '        local(zz, zdex, usercount)
    'declare long getnetnames in nohibit.dll string domin, string @usersout
    '        zz = space(32768)
    '        domcount = getservers("SERVRAY")
    'do getconn
    '            oDom = oConnection.Execute("select SUSER_SNAME()")
    'if rat('\',oDom.Fields(0).value)>0
    '  mydomain=subs(oDom.Fields(0).value,1,rat('\',oDom.Fields(0).value)-1)
    '            Else
    '  mydomain= getenv('USERDOMAIN')
    '  holderrr=on("ERROR")
    '  lastchance=False
    '  on Error lastchance=True
    '                If "" = mydomain Then
    '    oWSHNet = CREATEOBJECT('Wscript.Network')
    '                    mydomain = oWSHNet.UserDomain
    '                End If
    '  on Error &holderrr
    '                If lastchance Then
    '                    domcount = getservers("SERVRAY")
    '    mydomain = servray(1]
    '                End If
    '            End If
    '            oDom.Close()
    '            oDom = ""
    '            release(oDom)
    'do dropconn
    '                userdex = 0
    '                For zdom = 1 To domcount
    '  usercount=getnetnames("\\"+servray(zdom]+chr(0),@zz)
    '                    zz = trim(zz)
    '  public &rayname.(max(1,userdex+usercount)]
    '  &rayname.(1]=""
    '                    _MLINE = 0
    '                    For userdex = 1 To usercount
    '    &rayname.(userdex]=mydomain+"\"+mline(zz,1,_MLINE)
    '                    Next
    '                    userdex = userdex - 1
    '                Next
    '                release(servray)
    '                Return usercount

    'function getservers
    '        parameters(rayname)
    '        local(zz, zdex, usercount)
    'declare long getnetservers in nohibit.dll string domin, string @usersout
    '        zz = space(32768)
    'usercount=getnetservers("\\"+getenv("USERDOMAIN")+chr(0),@zz)
    '        zz = trim(zz)
    'public &rayname.(max(1,usercount)]
    '&rayname.(1]=""
    '        _MLINE = 0
    '        For zdex = 1 To usercount
    '  &rayname.(zdex]=mline(zz,1,_MLINE)
    '        Next
    '        Return usercount
    Private Sub form_resize_code()
        ' The following code should be placed in the load procedure of each form and uncommented

        'ToDoForm = Me
        'origHeight = Me.Height
        'origWidth = Me.Width
        'Dim daCliInfo As New OdbcDataAdapter
        'Dim dsCliInfo As New DataSet
        'Dim z As Integer
        'ReDim Preserve Me.ControlHeights(Me.Controls.Count)
        'ReDim Preserve Me.ControlWidths(Me.Controls.Count)
        'ReDim Preserve Me.ControlTops(Me.Controls.Count)
        'ReDim Preserve Me.ControlLefts(Me.Controls.Count)
        'ReDim Preserve Me.ControlFontSizes(Me.Controls.Count)
        'For z = 0 To Me.Controls.Count - 1
        '    Me.ControlHeights(z) = Me.Controls(z).Height
        '    Me.ControlWidths(z) = Me.Controls(z).Width
        '    Me.ControlTops(z) = Me.Controls(z).Top
        '    Me.ControlLefts(z) = Me.Controls(z).Left
        '    Try
        '        Me.ControlFontSizes(z) = Me.Controls(z).Font.Size
        '    Catch ex As Exception
        '        Me.ControlFontSizes(z) = 0
        '    End Try
        'Next

        'Me.Visible = True
        'Me.origHeight = Me.ClientSize.Height
        'Me.origWidth = Me.ClientSize.Width
        'Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        'Width = PPSMainForm.ClientRectangle.Width
        'Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        'Left = 0
        'For z = 0 To Me.Controls.Count - 1
        '    ResizeMe(Me.Controls(z), Me, z)
        'Next
    End Sub
    Public Function ISOFileIO(ByVal txtFile As String, ByVal txtLine As String, ByVal FileOperand As String) As String
        'Valid FileOperand values are:  
        '    READLINE - Read a single line from a file
        '    READFILE - Read the entire file into a string variable
        '    WRITENEW - Write a string variable to a file (Overwrite)
        '    WRITEAPPEND - write a string variable to a file (Append)
        '    DELETE or ERASE - Remove an Isolated store
        '    GETDIR - Returns the directory (path) of a file
        Dim isoStore As IsolatedStorageFile
        isoStore = IsolatedStorageFile.GetStore(IsolatedStorageScope.User Or IsolatedStorageScope.Assembly Or IsolatedStorageScope.Domain Or IsolatedStorageScope.Roaming, Nothing, Nothing)
        Dim filenames As String()
        Dim file As String
        If FileOperand.Trim.ToUpper = "GETDIR" Then
            Dim PathNames As String()
            Dim Path, name As String
            Path = ""
            Try
                PathNames = isoStore.GetDirectoryNames(txtFile)
                For Each name In PathNames
                    Path = Path & name & "\"
                Next
            Catch ex As Exception
                Path = ""
            End Try
            Return Path
        ElseIf FileOperand.Trim.ToUpper = "READLINE" Then
            Try
                filenames = isoStore.GetFileNames(txtFile)
                For Each file In filenames
                    Dim reader As New StreamReader(New IsolatedStorageFileStream(txtFile, FileMode.Open, isoStore))
                    txtLine = reader.ReadLine
                    reader.Close()
                Next
                'Return True
                Return txtLine
            Catch ex As Exception
                MsgBox("Error: Unable to read file " & txtFile & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assessments")
                Return "False"
            End Try
        ElseIf FileOperand.Trim.ToUpper = "READFILE" Then
            Try
                filenames = isoStore.GetFileNames(txtFile)
                For Each file In filenames
                    Dim reader As New StreamReader(New IsolatedStorageFileStream(txtFile, FileMode.Open, isoStore))
                    txtLine = reader.Read
                    reader.Close()
                Next
                Return txtLine
            Catch ex As Exception
                MsgBox("Error: Unable to read file " & txtFile & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assessments")
                Return "False"
            End Try
        ElseIf FileOperand.Trim.ToUpper = "WRITENEW" Then
            Try
                Dim writer As New StreamWriter(New IsolatedStorageFileStream(txtFile, FileMode.Create, isoStore))
                writer.Write(txtLine)
                writer.Close()
                Return "True"
            Catch ex As Exception
                MsgBox("Error: Unable to write file " & txtFile & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assessments")
                Return "False"
            End Try
        ElseIf FileOperand.Trim.ToUpper = "WRITEAPPEND" Then
            Try
                Dim writer As New StreamWriter(New IsolatedStorageFileStream(txtFile, FileMode.Append, isoStore))
                writer.Write(txtLine)
                writer.Close()
                Return "True"
            Catch ex As Exception
                MsgBox("Error: Unable to write file " & txtFile & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assessments")
                Return "False"
            End Try
        ElseIf FileOperand.Trim.ToUpper = "ERASE" Or FileOperand.Trim.ToUpper = "DELETE" Then
            filenames = isoStore.GetFileNames(txtFile)
            isoStore.Remove(filenames(0))

        End If
    End Function

    Public Function InchesToPoints(ByVal pInches As Double) As Double
        If pInches < 0 Then
            Return 0
        Else
            'Return (72 * pInches)
            Return Math.Round(72 * pInches)
        End If
    End Function
    Public Function MkBool(ByVal BoolStr As String) As Boolean
        If BoolStr.ToUpper = "TRUE" Then
            Return True
        Else
            Return False
        End If
    End Function
    Public Function GetaKey(ByVal TabletoKey As String) As Integer
        'parameters(tabletokey)
        Dim keytouse, tableraydex, keyoftable, nextkey, nextserverkey As Integer
        Dim reclose As Boolean
        Dim TableKeyName As String
        'local(keytouse, oKeyServr, reclose, elog, tableraydex, keyoftable, nextkey)
        keytouse = 0
        reclose = False
        'elog = ""
        getconn()
        Dim daKey As New OdbcDataAdapter
        Dim dsKey As New DataSet
        Try
            oCmd.CommandText = "SELECT nextkey from keyservr where rtrim(tablename)='" + TabletoKey.ToLower.Trim + "'"
            daKey.SelectCommand = oCmd
            Dim cbKey As OdbcCommandBuilder = New OdbcCommandBuilder(daKey)
            daKey.Fill(dsKey, "keyservr")
        Catch ex As Exception
            MsgBox("Error: Unable to access table KEYSERVR for table to key - " & TabletoKey.ToUpper.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
        End Try
        Dim KeyRow As DataRow
        If dsKey.Tables("keyservr").Rows.Count > 0 Then
            For Each KeyRow In dsKey.Tables("keyservr").Rows
                keytouse = KeyRow("nextkey")
                KeyRow("nextkey") = KeyRow("nextkey") + 1
                Try
                    'daKey.Update(dsKey)
                    Dim oConn = New OdbcConnection

                    oConn.ConnectionString = strconn

                    Dim oAdapt As New OdbcCommand("UPDATE KEYSERVR SET NEXTKEY='" & keytouse + 1 & "' where rtrim(tablename)='" + TabletoKey.ToLower.Trim + "'", oConn)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Error: Unable to update table KEYSERVR - " & TabletoKey.ToUpper.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Update KeyServr")
                End Try

            Next
        Else
            Dim TableFound As Boolean
            TableFound = False
            Dim i As Integer
            For i = 0 To TableNames.GetUpperBound(0) ' To tabledex
                If TableInfo(i).TableName.ToUpper.Trim = TabletoKey.ToUpper.Trim Then
                    TableKeyName = TableInfo(i).TableKeyName
                    TableFound = True
                    Exit For
                End If
            Next
            'Dim TableKeyName As String = ""
            If TableFound = False Then
                If TabletoKey.ToLower.Trim = "pictures" Then
                    TableKeyName = "picture_key"
                Else
                    TableKeyName = TabletoKey.ToLower.Trim & "_key"
                End If
            End If
            Try
                oCmd.CommandText = "SELECT MAX(" & TableKeyName & ") AS LASTKEY FROM " & TabletoKey.ToUpper.Trim
                daKey.SelectCommand = oCmd
                daKey.Fill(dsKey, "keyservr")
            Catch ex As Exception
                MsgBox("Error: Unable to max key for table - " & TabletoKey.ToUpper.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            If dsKey.Tables("keyservr").Rows.Count > 0 Then
                For Each KeyRow In dsKey.Tables("keyservr").Rows
                    If IsDBNull(KeyRow("lastkey")) Then
                        nextkey = 1
                    Else
                        nextkey = KeyRow("lastkey") + 1
                    End If
                    'KeyRow("nextkey") = KeyRow("nextkey") + 1
                    'daKey.Update(dsKey)
                Next
            Else
                nextkey = 1
            End If
            Dim daKeySvr As New OdbcDataAdapter
            Dim dsKeySvr As New DataSet
            Try
                oCmd.CommandText = "SELECT MAX(KEYSRV_KEY) AS LASTKEY FROM KEYSERVR"
                daKeySvr.SelectCommand = oCmd
                daKeySvr.Fill(dsKeySvr, "keysvr")
            Catch ex As Exception
                MsgBox("Error: Unable to select max key for table - KEYSERVR : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            If dsKeySvr.Tables("keysvr").Rows.Count > 0 Then
                Dim KeySvrRow As DataRow
                For Each KeySvrRow In dsKeySvr.Tables("keysvr").Rows
                    nextserverkey = KeySvrRow("lastkey") + 1
                Next
            Else
                nextserverkey = 1
            End If
            Try
                oCmd.CommandText = "INSERT KEYSERVR (TABLENAME, NEXTKEY, KEYSRV_KEY) VALUES('" & TabletoKey.ToLower.Trim & "', " & nextkey.ToString.Trim & ", " + nextserverkey.ToString.Trim & ")"
                oCmd.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox("Error: Unable to insert into table - KEYSERVR for key " & nextserverkey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            Try
                oCmd.CommandText = "SELECT nextkey from keyservr where rtrim(tablename)='" + TabletoKey.ToLower.Trim + "'"
                daKey.SelectCommand = oCmd
                daKey.Fill(dsKey, "keyservr2")
            Catch ex As Exception
                MsgBox("Error: Unable to access table KEYSERVR for table to key - " & TabletoKey.ToUpper.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            Dim rowKey As DataRow
            For Each rowKey In dsKey.Tables("keyservr2").Rows
                keytouse = rowKey("nextkey")
                rowKey("nextkey") = keytouse + 1
                'daKey.Update(dsKey)
                oCmd.CommandText = "UPDATE KEYSERVR SET NEXTKEY= '" + (keytouse + 1).ToString.Trim + "' WHERE rtrim(tablename)='" + TabletoKey.ToLower.Trim + "'"
                oCmd.ExecuteNonQuery()
            Next

        End If
        Return keytouse


        'If oKeyServr.eof Then
        '     oKeyServr.Close()
        '     oKeyCust = CreateObject("ADODB.Recordset")
        '     oKeyCust.ActiveConnection = oConnection
        '     = ascan(tablenames, upper(tabletokey))
        '     If tableraydex > 0 Then
        '           keyoftable=tablekeys(tableraydex]
        '     Else
        '           keyoftable = lower(tabletokey) + "_key"
        '     End If
        '     oKeyCust.Open("SELECT MAX(" + keyoftable + ") AS LASTKEY FROM " + upper(tabletokey), , 1, 2)
        '     If isnull(oKeyCust.Fields("LASTKEY").value) Then
        '       nextkey = 1
        '     Else
        '       nextkey = oKeyCust.Fields("LASTKEY").value + 1
        '     End If
        '     oKeyCust.Close()
        '     oKeyCust.Open("SELECT MAX(KEYSRV_KEY) AS LASTKEY FROM KEYSERVR", , 1, 2)
        '     If isnull(oKeyCust.Fields("LASTKEY").value) Then
        '       nextserverkey = 1
        '     Else
        '       nextserverkey = oKeyCust.Fields("LASTKEY").value + 1
        '     End If
        '     oKeyCust.Close()
        '     oKeyCust = ""
        '     oConnection.Execute("INSERT KEYSERVR (TABLENAME, NEXTKEY, KEYSRV_KEY) VALUES('" + lower(tabletokey) + "', " + LTrim(Str(nextkey, 14)) + ", " + LTrim(Str(nextserverkey, 14)) + ")")
        '     oKeyServr.Open("SELECT nextkey from keyservr where rtrim(tablename)='" + Trim(lower(tabletokey)) + "'", , 1, 2)
        'End If
        'keytouse = oKeyServr.Fields("nextkey").value
        'oKeyServr.Fields("nextkey").value = oKeyServr.Fields("nextkey").value + 1
        'oKeyServr.Update()
        'oKeyServr.Close()
        'oKeyServr = ""
        'For Each Error In oConnection.Errors
        '  if error.number<>0
        '    elog=elog+Error.Description+transform(Error.Number)+chr(13)+chr(10)
        '  End If
        'Next Error
        'If "" <> elog Then
        '    timedmessage(elog)
        'End If
        'do dropconn
        'Return keytouse

    End Function
    Public Function xmlFiletoArray(ByVal XMLfile As String) As Array
        Dim ray(0, 1) As String
        Dim wc As String
        wc = ISOFileIO(XMLfile, "", "ReadFile")
        Dim outstr, raytype, ret As String
        Dim root As System.Xml.XmlElement
        Dim rayro, rayco As Integer
        'If Type(rayname) = "U" Then
        'public &rayname.[1,2]
        'End If
        If "" = XMLfile Then
            ret = ""
        Else
            Dim oXmlDoc As Xml.XmlDocument '= CreateObject("MSXML2.DOMDocument")
            'strtofile(instring, addbs(sys(2023)) + "arraytmp.xml")
            oXmlDoc.Load(wc) '(addbs(sys(2023)) + "arraytmp.xml")
            root = oXmlDoc.DocumentElement
            rayro = root.GetAttribute("ROWS") - 1
            rayco = root.GetAttribute("COLUMNS") - 1
            ReDim ray(rayro, rayco) 'declare &rayname.[rayro,rayco]
            Dim ColNode As System.Xml.XmlNode
            Dim z, y As Integer
            For z = 0 To rayro
                For y = 0 To rayco
                    ColNode = root.ChildNodes(z - 1).ChildNodes(y - 1)
                    If ColNode.Attributes("TYPE").ToString = "C" Then
                        ray(z, y) = ColNode.Value
                    ElseIf ColNode.Attributes("TYPE").ToString = "N" Then
                        ray(z, y) = Val(ColNode.Value)
                    ElseIf ColNode.Attributes("TYPE").ToString = "L" Then
                        ray(z, y) = IIf(ColNode.Value = "1", True, False)
                    ElseIf ColNode.Attributes("TYPE").ToString = "D" Or ColNode.Attributes("TYPE").ToString = "T" Then
                        ray(z, y) = CDate(ColNode.Value)
                        'ElseIf ColNode.Attributes("TYPE").ToString = "T" Then
                        '    ray(z, y) = ttod(ColNode.text)
                    End If
                Next
            Next
            'oXmlDoc = ""
            'release(oXmlDoc)
            'Erase (addbs(sys(2023)) + "arraytmp.xml")
            'ret = rayname
        End If
        Return ray
    End Function
    Public Function xmlStringtoArray(ByVal XMLstring As String) As Array
        Dim ray(0, 1) As String
        Dim wc As String
        Dim outstr, raytype, ret As String
        Dim root As System.Xml.XmlElement
        Dim rayro, rayco As Integer
        'If Type(rayname) = "U" Then
        'public &rayname.[1,2]
        'End If
        If "" = XMLstring Then
            ret = ""
        Else
            Dim oXmlDoc As Xml.XmlDocument '= CreateObject("MSXML2.DOMDocument")
            'strtofile(instring, addbs(sys(2023)) + "arraytmp.xml")
            oXmlDoc.Load(XMLstring) '(addbs(sys(2023)) + "arraytmp.xml")
            root = oXmlDoc.DocumentElement
            rayro = root.GetAttribute("ROWS") - 1
            rayco = root.GetAttribute("COLUMNS") - 1
            ReDim ray(rayro, rayco) 'declare &rayname.[rayro,rayco]
            Dim ColNode As System.Xml.XmlNode
            Dim z, y As Integer
            For z = 0 To rayro
                For y = 0 To rayco
                    ColNode = root.ChildNodes(z - 1).ChildNodes(y - 1)
                    If ColNode.Attributes("TYPE").ToString = "C" Then
                        ray(z, y) = ColNode.Value
                    ElseIf ColNode.Attributes("TYPE").ToString = "N" Then
                        ray(z, y) = Val(ColNode.Value)
                    ElseIf ColNode.Attributes("TYPE").ToString = "L" Then
                        ray(z, y) = IIf(ColNode.Value = "1", True, False)
                    ElseIf ColNode.Attributes("TYPE").ToString = "D" Or ColNode.Attributes("TYPE").ToString = "T" Then
                        ray(z, y) = CDate(ColNode.Value)
                        'ElseIf ColNode.Attributes("TYPE").ToString = "T" Then
                        '    ray(z, y) = ttod(ColNode.text)
                    End If
                Next
            Next
            'oXmlDoc = ""
            'release(oXmlDoc)
            'Erase (addbs(sys(2023)) + "arraytmp.xml")
            'ret = rayname
        End If
        Return ray
    End Function

    Public Function checkauthkey(ByVal hashme As String)
        Dim HP_HASHSIZE, HP_HASHVAL, HP_ALGID, chdret, cchret, whynot, CALG_MD5, hashres As Integer
        Dim cghpret As Integer
        'Dim hashout As String
        'declare long bin2hex in nohibit.dll string, string, long
        'declare long hex2bin in nohibit.dll string, string, long
        'declare integer RegOpenKey in Win32API integer nHKey,string cSubKey,integer @nHandle

        '*** Create a new Key
        'declare integer RegCreateKey in Win32API integer nHKey,string cSubKey,integer @nHandle

        '*** Close an open Key
        'declare integer RegCloseKey in Win32API integer nHKey

        'Declare Integer GetLastError in win32api
        'Declare Integer CryptAcquireContext in win32api Integer @Prov, String @kContainer, String @Provider, Integer ProvType, Integer flags
        'Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" (phProv As Long, pszContainer As String, pszProvider As String, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long


        If fatchance Then
            ident = False
        Else
            Try
                Dim cspParams As New CspParameters
                cspParams.KeyContainerName = ""
                Dim RSAalg As New RSACryptoServiceProvider(cspParams)
                RSAalg.PersistKeyInCsp = True
                Try
                    Dim md5 As New MD5CryptoServiceProvider
                    'If Right(hashme, 1) <> Chr(0) Then
                    'hashme = hashme & Chr(0)
                    'End If
                    Dim hashme2 As Byte()
                    Dim myAscii As New ASCIIEncoding

                    'Convert the data string to a byte array.
                    hashme2 = myAscii.GetBytes(hashme)

                    Dim hashout As Byte() = md5.ComputeHash(hashme2)
                    Dim hashoutlen As Integer = hashout.Length
                    Dim queryret As String
                    Dim openret As Integer
                    Dim subkey As String = "Software\HabSoft\PPS EE Authorization"
                    Dim masterkey As Integer = HKEY_LOCAL_MACHINE
                    Dim keybuf As System.Array '= Space(255)
                    Dim keyhandle As Integer = 0
                    Dim keybuflen As Integer = 255
                    Dim REG_BIN As Integer = 3
                    Dim REG_BIN2 As Integer = 0
                    ident = True
                    Dim rk As RegistryKey = Registry.LocalMachine
                    Dim keyobj, keyobj1, keyobj2, keyobj3 As RegistryKey
                    Try
                        Try
                            keyobj = rk.OpenSubKey("Software")
                            keyobj2 = keyobj.OpenSubKey("HabSoft")
                            keyobj3 = keyobj2.OpenSubKey("PPS EE Authorization")
                            keybuf = keyobj3.GetValue("")
                            keybuflen = keybuf.Length
                        Catch ex3 As Exception
                            Try
                                keyobj = rk.OpenSubKey("Software")
                                keyobj1 = keyobj.OpenSubKey("Wow6432Node")
                                keyobj2 = keyobj1.OpenSubKey("HabSoft")
                                keyobj3 = keyobj2.OpenSubKey("PPS EE Authorization")
                                keybuf = keyobj3.GetValue("")
                                keybuflen = keybuf.Length
                            Catch ex4 As Exception
                                MsgBox("Error: Unable to find PPS EE Authorization in the system registry", MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                            End Try
                        End Try

                        'openret=regopenkey(masterkey,subkey,@keyhandle)
                        'openret = RegOpenKey(masterkey, subkey, keyhandle)
                        'If openret = 2 Then
                        '*createret=regcreatekey(masterkey,subkey,@keyhandle)
                        '*storeret=regstorestring(keyhandle,"",0,REG_BIN,hashout,hashoutlen)
                        'ident = False
                        'End If
                        'queryret=RegQueryValueEx(keyhandle,"",0,@REG_BIN2,@keybuf,@keybuflen)
                        'queryret = RegQueryValueEx(keyhandle, "", 0, REG_BIN2, keybuf, keybuflen)
                        If keybuflen = hashoutlen Then
                            Dim z As Integer
                            For z = 0 To hashoutlen - 1
                                ident = ident And keybuf(z) = hashout(z) 'subs(keybuf,z,1)==subs(hashout,z,1)
                            Next
                        Else
                            ident = False
                        End If
                        Dim wc As String
                        wc = RegCloseKey(keyhandle)
                    Catch ex2 As Exception
                        MsgBox("Error: " & ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    Finally
                        Try
                            keyobj3.Close()
                        Catch ex3 As Exception
                        End Try
                        Try
                            keyobj2.Close()
                        Catch ex3 As Exception
                        End Try
                        Try
                            keyobj.Close()
                        Catch ex3 As Exception
                        End Try
                    End Try
                    Catch ex As Exception
                        MsgBox("Hashing Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                    End Try
            Catch e As ArgumentNullException
                'Catch this exception in case the encryption did
                'not succeed.
                MsgBox("Key Creation Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
            End Try



            '    MS_DEF_PROV = "Microsoft Base Cryptographic Provider v1.0"
            '    PROV_RSA_FULL = 1
            '    CRYPT_NEWKEYSET = 8
            '    ProviderContext = IntPtr.Zero
            '    Try
            '        cacret = CryptAcquireContext(ProviderContext, 0, MS_DEF_PROV, PROV_RSA_FULL, 0)
            '        fatchance = False
            '        If cacret = 0 Then
            '            whynot = GetLastError()
            '            If whynot = -2146893802 Then
            '                'cacret=CryptAcquireContext(@ProviderContext,0,MS_DEF_PROV,PROV_RSA_FULL,CRYPT_NEWKEYSET)
            '                cacret = CryptAcquireContext(ProviderContext, 0, MS_DEF_PROV, PROV_RSA_FULL, CRYPT_NEWKEYSET)
            '                If cacret = 0 Then
            '                    fatchance = True
            '                    ident = False
            '                    MsgBox("Your machine will not allow us to create a cryptographic key set required for software security:" + Chr(13) + Chr(10) + "CryptAcquireContext Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            '                End If
            '            Else
            '                ident = False
            '                fatchance = True
            '                MsgBox("CryptAcquireContext Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            '            End If
            '        End If

            '    Catch ex As Exception
            '        MsgBox("Error: " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly)
            '    End Try
            '    If Not fatchance Then
            '        CALG_MD5 = 32768 + 3
            '        hashres = 0
            '        'cchret=CryptCreateHash(ProviderContext,CALG_MD5,0,0,@hashres)
            '        Try
            '            cchret = CryptCreateHash(ProviderContext, CALG_MD5, 0, 0, hashres)
            '            If cchret = 0 Then
            '                MsgBox("CryptCreateHash Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            '            End If
            '            chdret = CryptHashData(hashres, hashme, Len(hashme), 0)
            '            If chdret = 0 Then
            '                MsgBox("CryptHashData Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            '            End If

            '        Catch ex As Exception
            '            MsgBox("Error: " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly)
            '        End Try
            '        'hashout = Space(255)
            '        hashoutlen = 0
            '        HP_ALGID = 1
            '        HP_HASHVAL = 2
            '        HP_HASHSIZE = 4

            '        Try
            '            'cghpret=CryptGetHashParam(hashres,HP_HASHVAL,@hashout,@hashoutlen,0)
            '            cghpret = CryptGetHashParam(hashres, HP_HASHVAL, CStr(VariantType.Null), hashoutlen, 0)
            '            If cghpret = 0 Then
            '                If GetLastError() = 234 Then
            '                    hashout = New String(vbNullChar, hashoutlen + 1)
            '                    'cghpret=CryptGetHashParam(hashres,HP_HASHVAL,@hashout,@hashoutlen,0)
            '                    cghpret = CryptGetHashParam(hashres, HP_HASHVAL, hashout, hashoutlen, 0)
            '                    If cghpret = 0 Then
            '                        MsgBox("CryptGetHashParam Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            '                    End If
            '                Else
            '                    MsgBox("CryptGetHashParam Error: " + GetLastError().ToString, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            '                End If
            '            End If

            '        Catch ex As Exception
            '            MsgBox("Error: " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly)

            '        End Try

            '        '*!*	#define ALG_SID_MD5                     3
            '        '*!*	#define ALG_TYPE_ANY                    (0)
            '        '*!*	#define ALG_CLASS_HASH                  (4 << 13) 4 * (2**13)
            '        '*!*	#define CALG_MD5				(ALG_CLASS_HASH | ALG_TYPE_ANY | ALG_SID_MD5)

            '        Dim queryret As String
            '        Dim openret As Integer
            '        Dim subkey As String = "Software\HabSoft\PPS EE Authorization"
            '        Dim masterkey As Integer = HKEY_LOCAL_MACHINE
            '        Dim keybuf As System.Array '= Space(255)
            '        Dim keyhandle As Integer = 0
            '        Dim keybuflen As Integer = 255
            '        Dim REG_BIN As Integer = 3
            '        Dim REG_BIN2 As Integer = 0
            '        ident = True
            '        Try

            '            Dim rk As RegistryKey = Registry.LocalMachine
            '            Dim keyobj, keyobj2, keyobj3 As RegistryKey
            '            keyobj = rk.OpenSubKey("Software")
            '            keyobj2 = keyobj.OpenSubKey("HabSoft")
            '            keyobj3 = keyobj2.OpenSubKey("PPS EE Authorization")
            '            keybuf = keyobj3.GetValue("")
            '            keybuflen = keybuf.Length

            '            'openret=regopenkey(masterkey,subkey,@keyhandle)
            '            'openret = RegOpenKey(masterkey, subkey, keyhandle)
            '            'If openret = 2 Then
            '            '*createret=regcreatekey(masterkey,subkey,@keyhandle)
            '            '*storeret=regstorestring(keyhandle,"",0,REG_BIN,hashout,hashoutlen)
            '            'ident = False
            '            'End If
            '            'queryret=RegQueryValueEx(keyhandle,"",0,@REG_BIN2,@keybuf,@keybuflen)
            '            'queryret = RegQueryValueEx(keyhandle, "", 0, REG_BIN2, keybuf, keybuflen)
            '            If keybuflen = hashoutlen Then
            '                Dim z As Integer
            '                For z = 1 To hashoutlen
            '                    ident = ident And keybuf(z) = hashout.Substring(z, 1) 'subs(keybuf,z,1)==subs(hashout,z,1)
            '                Next
            '            Else
            '                ident = False
            '            End If
            '            Dim wc As String
            '            wc = RegCloseKey(keyhandle)

            '        Catch ex As Exception
            '            MsgBox("Error: " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly)

            '        End Try
            '    End If
        End If
        Return ident
    End Function
    Public Function memlines(ByVal memo As String) As Integer
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim tempmemoray(0) As String
        tempmemoray = memo.Split(cr)
        Dim memoarray(tempmemoray.GetLength(0))
        'ReDim Me.taskanalarray(tempmemoray.GetLength(0))
        'Me.taskanalarray = tempmemoray
        memoarray = tempmemoray
        Dim taro As String
        Dim z As Integer
        For z = 0 To memoarray.GetUpperBound(0) 'memoarray.Length - 1
            'memoarray(z) = 1
            If memoarray(z) <> "" Then
                If memoarray(z).Chars(0) = Chr(10) Then
                    memoarray(z) = memoarray(z).Remove(0, 1)
                End If
            End If
        Next
        Return memoarray.GetUpperBound(0)
    End Function
    Public Function mline(ByVal memo As String, ByRef lineno As Integer, Optional ByRef offset As Integer = 0) As String
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim tempmemoray(0) As String
        tempmemoray = memo.Split(cr)
        Dim memoarray(tempmemoray.GetLength(0))
        'ReDim Me.taskanalarray(tempmemoray.GetLength(0))
        'Me.taskanalarray = tempmemoray
        memoarray = tempmemoray
        Dim taro As String
        Dim z As Integer
        For z = 0 To memoarray.GetUpperBound(0) 'memoarray.Length - 1
            'memoarray(z) = 1
            If memoarray(z) <> "" Then
                If memoarray(z).Chars(0) = Chr(10) Then
                    memoarray(z) = memoarray(z).Remove(0, 1)
                End If
            End If
        Next
        Return memoarray(lineno)
    End Function
    Function CheckEZClaim(ByRef p_FN As String) As Integer
        'lparameters(p_FN)

        'declare integer RegOpenKey in Win32API ;
        '  integer nHKey, string  cSubKey, integer @nHandle
        'declare integer RegCloseKey in Win32API ;
        '  integer nHKey
        'declare RegQueryValueEx in WIN32API ;
        '  integer nHKey, string lpszValueName, integer dwReserved, integer @lpdwType, string @lpbData, integer @lpcbData

        Dim intRetCode, intHiveKey, intLenFileName, intRType, pintHandle As Integer
        Dim strSubKey, strValName, strFileName As String
        Dim bHaveEZClaim As Boolean
        Dim intRC As Integer = 0
        p_FN = ""    '&& Initialize the EZClaim Database Name



        Dim subkey As String = "SOFTWARE\CIM Consulting\EZClaim"
        Dim masterkey As Integer = HKEY_CURRENT_USER
        Dim keybuf As System.Array '= Space(255)
        Dim keyhandle As Integer = 0
        Dim keybuflen As Integer = 255
        Dim REG_BIN As Integer = 3
        Dim REG_BIN2 As Integer = 0
        ident = True
        intRetCode = 1      '&&  Failure to find EZClaim Access Database
        Dim rk As RegistryKey = Registry.CurrentUser
        Dim keyobj, keyobj2, keyobj3, keyobj4 As RegistryKey
        Try
            keyobj = rk.OpenSubKey("Software")
            'intRetCode = -2      '&&  Failure to find EZClaim Access Database
            keyobj2 = keyobj.OpenSubKey("CIM Consulting")
            If Not keyobj2 Is Nothing Then
                keyobj3 = keyobj2.OpenSubKey("EZClaim")
                If Not keyobj3 Is Nothing Then
                    keyobj4 = keyobj3.OpenSubKey("Defaults")
                    If Not keyobj4 Is Nothing Then
                        p_FN = keyobj4.GetValue("Database")
                        If Not p_FN Is Nothing Then
                            keybuflen = keybuf.Length
                            p_FN = p_FN.Substring(1, keybuflen - 1)  '&& Strip off ending null and anything else
                            intRetCode = IIf(File.Exists(p_FN), 0, -3)                      '&& If exists on disk, rc=0; if failure, rc=-3
                        Else
                            intRetCode = -1      '&&  Failure to find EZClaim Access Database
                        End If
                    Else
                        intRetCode = -2
                    End If
                Else
                    intRetCode = 1
                End If
            Else
                intRetCode = 1
            End If
        Catch ex2 As Exception
            MsgBox("Error: " & ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        Finally
            Try
                keyobj4.Close()
            Catch ex3 As Exception
            End Try
            Try
                keyobj3.Close()
            Catch ex3 As Exception
            End Try
            Try
                keyobj4.Close()
            Catch ex3 As Exception
            End Try
            Try
                keyobj.Close()
            Catch ex3 As Exception
            End Try
        End Try

        'intHiveKey = HKEY_CURRENT_USER
        'pintHandle = 0
        'strSubKey = "SOFTWARE\CIM Consulting\EZClaim"
        'bHaveEZClaim = False

        'intRetCode = RegOpenKey(intHiveKey, strSubKey, pintHandle)
        'bHaveEZClaim = (intRetCode = ERROR_SUCCESS)

        'If bHaveEZClaim Then
        '    intHiveKey = HKEY_CURRENT_USER
        '    pintHandle = 0
        '    strSubKey = "SOFTWARE\CIM Consulting\EZClaim\Defaults"
        '    intRetCode = RegOpenKey(intHiveKey, strSubKey, pintHandle)
        '    If intRC = ERROR_SUCCESS Then
        '        strValName = "Database" + Chr(0)   '&& Must be null delimited
        '        strFileName = Space(255)          '&& Will be filled in by RegQueryValueEx function
        '        intLenFileName = Len(strFileName)    '&& Will be filled in by RegQueryValueEx function
        '        intRType = 0                   '&& Will be filled in by RegQueryValueEx function
        '        intRetCode = RegQueryValueEx(pintHandle, strValName, 0, intRType, strFileName, intLenFileName)
        '        If "L" = VarType(intRC) Then
        '            If intRC = True Then
        '                intRetCode = ERROR_SUCCESS
        '            Else
        '                intRetCode = -1      '&&  Failure to find EZClaim Access Database
        '            End If
        '        End If
        '        If intRC = ERROR_SUCCESS Then
        '            'p_FN = Trim(substr(strFileName, 1, intLenFileName - 1))  '&& Strip off ending null and anything else
        '            p_FN = strFileName.Substring(1, intLenFileName - 1)  '&& Strip off ending null and anything else
        '            intRetCode = IIf(File.Exists(p_FN), 0, -3)                      '&& If exists on disk, rc=0; if failure, rc=-3
        '        Else
        '            intRetCode = -1        '&&  Failure to find EZClaim Access Database
        '        End If
        '    Else
        '        intRetCode = -2          '&&  Failure to open key with database name
        '    End If
        'Else
        '    intRetCode = 1
        'End If
        'Dim wc As Integer
        'wc = RegCloseKey(pintHandle)
        Return intRetCode
    End Function

    '*==========================================================================================================
    '*  Check for an EZClaim (Access) Server for specified file and return server name.
    '*    Parm1:  EZClaim file name
    '*    Parm2:  Area to return BillingServer name
    '*    Return:  0:  Success, valid (MSAccess) server found for specified file.
    '*             1:  The linked billing server full filename does not match the EZClaim full filename.
    '*            -1:  No server for specified file.
    '*==========================================================================================================

    Function CheckBillingServer(ByRef p_FN, ByRef p_SN) As Integer
        'lparameters(p_FN, p_SN)

        Dim bServerFound, bServerTypeValid, bHaveEZDatabase As Boolean
        Dim intRetCode As Integer
        Dim strEZClaimFile As String
        bServerFound = False
        bServerTypeValid = False
        intRetCode = -1
        strEZClaimFile = IIf(p_FN = Nothing Or p_FN.Equals(System.DBNull.Value), "", p_FN.trim.toupper)
        bHaveEZDatabase = IIf(Len(Trim(p_FN)) > 0, True, False)

        Dim strServerName, strServerDataFile As String
        strServerName = ""
        strServerDataFile = ""

        '*  1.  Setup connection
        '        getconn()

        '*  2.  List the linked servers
        Dim daServers As New OdbcDataAdapter
        Dim dsServers As New DataSet
        oCmd.CommandText = "exec sp_linkedservers"
        daServers.SelectCommand = oCmd
        Try
            daServers.Fill(dsServers, "Servers")
        Catch ex As Exception
            MsgBox("Error: Unable to execute stored procedure sp_linkedservers" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Execute sp_linkedservers")
        End Try
        'oServers = oConnection.Execute("exec sp_linkedservers")

        '*  3.  Search the list

        bServerFound = False
        Dim strServerType As String
        If dsServers.Tables(0).Rows.Count > 0 Then
            Dim rowServers As DataRow
            For Each rowServers In dsServers.Tables(0).Rows
                strServerType = rowServers("SRV_PRODUCT").trim
                bServerTypeValid = strServerType.ToUpper = "OLE DB PROVIDER FOR JET"
                If bServerTypeValid Then
                    strServerDataFile = rowServers("SRV_DATASOURCE").trim.toupper
                    If Not (strServerDataFile = strEZClaimFile) Then
                        'IF "EZCLAIM"$upper(strServerDataFile)
                        If strServerDataFile.ToUpper.IndexOf("EZCLAIM") > 0 Then
                            strServerName = rowServers("SRV_NAME").trim
                            p_SN = strServerName
                            bServerFound = True
                            intRetCode = 0
                        Else
                            intRetCode = 1
                        End If
                    Else
                        strServerName = rowServers("SRV_NAME").trim
                        p_SN = strServerName
                        bServerFound = True
                        intRetCode = 0
                    End If
                End If
                If bServerFound Then
                    Exit For
                End If
            Next
        End If
        If bServerFound Then
            intRetCode = IIf(File.Exists(strServerDataFile), 0, -3) 'IIf(File.Exists(strEZClaimFile), 0, -3)
        Else
            intRetCode = 1
        End If

        '  on Error intRetCode = -5
        Dim ConStr As String
        If NotMixed Then
            ConStr = "Driver={SQL Server};Server=" + odbcservername.Trim + ";DATABASE=" + odbcdatabase.Trim + ";UID=;PWD="
        Else
            ConStr = "Driver={SQL Server};SERVER=" + odbcservername.Trim + ";DATABASE=" + odbcdatabase.Trim + ";UID=" + odbcusername.Trim + ";PWD=" + loginpass.Trim + ";"
        End If
        Dim oTestConnection As New OdbcConnection(ConStr)
        Dim oTestCmd As New OdbcCommand
        'oTestConnection = CreateObject("adodb.connection")

        Dim TestConnectionOpen As Boolean = False
        Try
            oTestConnection.Open()
            oTestCmd = oTestConnection.CreateCommand
            TestConnectionOpen = True
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim ViableServerSQL As String = "select count(*) from [EZCLAIM BILLING]...[Payer Table]"

        Dim daEZC As New OdbcDataAdapter
        Dim dsEZC As New DataSet
        oTestCmd.CommandText = ViableServerSQL
        daEZC.SelectCommand = oTestCmd

        Try
            daEZC.Fill(dsEZC, "EZC")
        Catch ex As Exception
            intRetCode = -5
            'MsgBox("Error: Unable to execute select count(*) from [EZCLAIM BILLING]...[Payer Table]" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Execute sp_linkedservers")
        End Try

        If Not intRetCode = -5 Then
            If dsEZC.Tables(0).Rows.Count > 0 Then 'Not oEZC.eof Then
                dsEZC.Clear()
                dsEZC.Dispose()
                dsEZC = Nothing
                daEZC.Dispose()
                daEZC = Nothing
            End If
        End If

        If TestConnectionOpen Then
            oTestConnection.Close()
            TestConnectionOpen = False
        End If
        '*  4.  Release Connection.
        oTestConnection.Dispose()
        oTestConnection = Nothing

        Return intRetCode
    End Function

    '*==========================================================================================================
    '*  Check for System Defaults being set for Payers, Providers, and Charges.
    '*    Parm:   None
    '*    Return:  0:  Success, default values found.
    '*            -1:  No defaults found.
    '*==========================================================================================================

    Function CheckBillingDefaults() As Integer
        Dim bHaveEZClaimServer As Boolean = False
        Dim intRetCode As Integer
        Dim strSQL As String
        intRetCode = -1
        strSQL = ""

        Dim bHaveICFMR As Boolean = False
        Dim bHaveWaiver As Boolean = False

        '*-  ICF/MR Payers and Providers
        Dim bHaveIPP As Boolean = False
        Dim bHaveISP As Boolean = False
        Dim bHaveIRP As Boolean = False
        Dim bHaveIFP As Boolean = False
        Dim bHaveIBP As Boolean = False

        '*-  ICF/MR Charges
        Dim bHaveIC1 As Boolean = False
        Dim bHaveIC2 As Boolean = False
        Dim bHaveIC3 As Boolean = False
        Dim bHaveIC4 As Boolean = False
        Dim bHaveIC5 As Boolean = False

        '*-  Waiver Payers and Providers
        Dim bHaveWPP As Boolean = False
        Dim bHaveWSP As Boolean = False
        Dim bHaveWRP As Boolean = False
        Dim bHaveWFP As Boolean = False
        Dim bHaveWBP As Boolean = False

        '*-  Waiver Charges
        Dim bHaveWC1 As Boolean = False
        Dim bHaveWC2 As Boolean = False
        Dim bHaveWC3 As Boolean = False
        Dim bHaveWC4 As Boolean = False
        Dim bHaveWC5 As Boolean = False

        '*  1.  Setup connection
        'getconn()

        '*  2.  Setup SQL
        strSQL = "SELECT TOP 1 "
        strSQL = strSQL + "p.ICFMR,  p.IPPayerKey as IPP, p.ISPayerKey as ISP, p.IRProvKey as IRP, p.IFProvKey as IFP, p.IBProvKey as IBP, "
        strSQL = strSQL + "p.Waiver, p.WPPayerKey as WPP, p.WSPayerKey as WSP, p.WRProvKey as WRP, p.WFProvKey as WFP, p.WBProvKey as WBP, "
        strSQL = strSQL + "c.IPPayerKey as IC1, c.ISPayerKey as IC2, c.IRProvKey as IC3, c.IFProvKey as IC4, c.IBProvKey as IC5, "
        strSQL = strSQL + "c.WPPayerKey as WC1, c.WSPayerKey as WC2, c.WRProvKey as WC3, c.WFProvKey as WC4, c.WBProvKey as WC5 "
        strSQL = strSQL + "FROM BillData as p "
        strSQL = strSQL + " LEFT OUTER JOIN BillData AS c ON p.ClientKey = c.ClientKey AND c.DefaultType = 1 "
        strSQL = strSQL + " LEFT OUTER JOIN BillData AS s ON p.ClientKey = s.ClientKey AND s.DefaultType = 32767 "
        strSQL = strSQL + "WHERE p.ClientKey = 0 AND p.DefaultType = 0 "

        '*  3.  Execute SQL
        Dim daBillDefs As New OdbcDataAdapter
        Dim dsBillDefs As New DataSet
        oCmd.CommandText = strSQL
        daBillDefs.SelectCommand = oCmd
        Try
            daBillDefs.Fill(dsBillDefs, "BillDefs")
        Catch ex As Exception
            MsgBox("Error: Unable to access Billing default values" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Data Access Failed")
        End Try

        '*  3.  Check what we have 
        If dsBillDefs.Tables(0).Rows.Count > 0 Then '((Not oDefault.eof) And (Not oDefault.bof)) Then
            Dim rowBillDefs As DataRow
            For Each rowBillDefs In dsBillDefs.Tables(0).Rows
                bHaveICFMR = IIf(rowBillDefs("ICFMR").Equals(System.DBNull.Value), False, IIf(rowBillDefs("ICFMR") > 0, True, False))
                bHaveWaiver = IIf(rowBillDefs("Waiver").Equals(System.DBNull.Value), False, IIf(rowBillDefs("Waiver") > 0, True, False))

                bHaveIPP = IIf(rowBillDefs("IPP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IPP") > 0, True, False))
                bHaveISP = IIf(rowBillDefs("ISP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("ISP") > 0, True, False))
                bHaveIRP = IIf(rowBillDefs("IRP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IRP") > 0, True, False))
                bHaveIFP = IIf(rowBillDefs("IFP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IFP") > 0, True, False))
                bHaveIBP = IIf(rowBillDefs("IBP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IBP") > 0, True, False))
                bHaveWPP = IIf(rowBillDefs("WPP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WPP") > 0, True, False))
                bHaveWSP = IIf(rowBillDefs("WSP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WSP") > 0, True, False))
                bHaveWRP = IIf(rowBillDefs("WRP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WRP") > 0, True, False))
                bHaveWFP = IIf(rowBillDefs("WFP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WFP") > 0, True, False))
                bHaveWBP = IIf(rowBillDefs("WBP").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WBP") > 0, True, False))
                bHaveIC1 = IIf(rowBillDefs("IC1").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IC1") > 0, True, False))
                bHaveIC2 = IIf(rowBillDefs("IC2").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IC2") > 0, True, False))
                bHaveIC3 = IIf(rowBillDefs("IC3").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IC3") > 0, True, False))
                bHaveIC4 = IIf(rowBillDefs("IC4").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IC4") > 0, True, False))
                bHaveIC5 = IIf(rowBillDefs("IC5").Equals(System.DBNull.Value), False, IIf(rowBillDefs("IC5") > 0, True, False))
                bHaveWC1 = IIf(rowBillDefs("WC1").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WC1") > 0, True, False))
                bHaveWC2 = IIf(rowBillDefs("WC2").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WC2") > 0, True, False))
                bHaveWC3 = IIf(rowBillDefs("WC3").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WC3") > 0, True, False))
                bHaveWC4 = IIf(rowBillDefs("WC4").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WC4") > 0, True, False))
                bHaveWC5 = IIf(rowBillDefs("WC5").Equals(System.DBNull.Value), False, IIf(rowBillDefs("WC5") > 0, True, False))
            Next
        End If

        '*  4.  Release Connection.
        'dropconn(oconnection)

        '*  5.  Compute billing default status.
        Dim bHaveIDefaults, bHaveWDefaults As Boolean
        bHaveIDefaults = IIf((bHaveIPP And bHaveIRP And bHaveIFP And bHaveIBP And bHaveIC1 And bHaveIC2), True, False)
        bHaveWDefaults = IIf((bHaveWPP And bHaveWRP And bHaveWFP And bHaveWBP And (bHaveWC1 Or bHaveWC2)), True, False)

        If (bHaveICFMR And bHaveIDefaults) Or (bHaveWaiver And bHaveWDefaults) Then
            intRetCode = 0
        End If

        Return intRetCode
    End Function
    Public Sub ExportProcedureCodes()
        'getconn()
        Dim z As Integer
        Dim TargFile As String
        If "" = m_procodefil Then
            'targfile=file.openfiledialog('*.xml',"XML File to export to")
        Else
            TargFile = m_procodefil
        End If
        Dim tq As String
        tq = tq = "SELECT ProcDescription, ProcCode, ProcProductCode, isnull(ProcModifier,'') as ProcModifier, ProcCharge, ProcID  FROM [" + strEZClaimServer.ToUpper + "]...[Procedure Code Library] as b ORDER BY b.ProcCode, b.ProcDescription"

        Dim daRays As New OdbcDataAdapter
        Dim dsRays As New DataSet
        oCmd.CommandText = tq
        daRays.SelectCommand = oCmd
        Try
            daRays.Fill(dsRays, "Rays")
        Catch ex As Exception
            MsgBox("Error: Unable to access [" + strEZClaimServer.ToUpper + "]...[Procedure Code Library] " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Unable to access EZClaim")
        End Try
        'Public ProductCodes(0) As struProductCodes
        If dsRays.Tables(0).Rows.Count > 0 Then
            ReDim ProductCodes(dsRays.Tables(0).Rows.Count - 1)
            Dim rowRay As DataRow
            z = 0
            For Each rowRay In dsRays.Tables(0).Rows
                ProductCodes(z).ProcDescription = rowRay("ProcDescription").trim
                ProductCodes(z).ProcCode = rowRay("ProcCode").trim
                ProductCodes(z).ProcProductCode = rowRay("ProcProductCode").trim
                ProductCodes(z).ProcModifer = rowRay("ProcModifier").trim
                ProductCodes(z).ProcCharge = rowRay("ProcCharge")
                ProductCodes(z).ProcID = rowRay("ProcID")
                z = z + 1
            Next
        Else
            ReDim ProductCodes(0)
            ProductCodes(0).ProcDescription = ""
            ProductCodes(0).ProcCode = ""
            ProductCodes(0).ProcProductCode = ""
            ProductCodes(0).ProcModifer = ""
            ProductCodes(0).ProcCharge = -9
            ProductCodes(0).ProcID = -9
        End If

        Dim oFile As System.IO.File
        Dim oWrite As System.IO.StreamWriter
        oWrite = oFile.CreateText(TargFile)

        oWrite.WriteLine("<?xml version=" + Chr(34) + "1.0" + Chr(34) + " ?>" + Chr(13) + Chr(10))
        oWrite.WriteLine("<ARRAY ROWS=" + Chr(34) + LTrim(Str(z - 1)) + Chr(34) + " COLUMNS=" + Chr(34) + "6" + Chr(34) + ">" + Chr(13) + Chr(10))
        Dim zz As Integer
        For zz = 1 To z - 1
            oWrite.WriteLine("  <ROW>" + Chr(13) + Chr(10))
            oWrite.WriteLine("    <COLUMN TYPE=" + Chr(34) + "C" + Chr(34) + ">" + ProductCodes(zz).ProcDescription.Trim + "</COLUMN>" + Chr(13) + Chr(10))
            oWrite.WriteLine("    <COLUMN TYPE=" + Chr(34) + "C" + Chr(34) + ">" + ProductCodes(zz).ProcCode.Trim + "</COLUMN>" + Chr(13) + Chr(10))
            oWrite.WriteLine("    <COLUMN TYPE=" + Chr(34) + "C" + Chr(34) + ">" + ProductCodes(zz).ProcProductCode.Trim + "</COLUMN>" + Chr(13) + Chr(10))
            oWrite.WriteLine("    <COLUMN TYPE=" + Chr(34) + "C" + Chr(34) + ">" + ProductCodes(zz).ProcModifer.Trim + "</COLUMN>" + Chr(13) + Chr(10))
            oWrite.WriteLine("    <COLUMN TYPE=" + Chr(34) + "Y" + Chr(34) + ">" + ProductCodes(zz).ProcCharge.ToString.Trim + "</COLUMN>" + Chr(13) + Chr(10))
            oWrite.WriteLine("    <COLUMN TYPE=" + Chr(34) + "N" + Chr(34) + ">" + ProductCodes(zz).ProcID.ToString.Trim + "</COLUMN>" + Chr(13) + Chr(10))
            oWrite.WriteLine("  </ROW>" + Chr(13) + Chr(10))
        Next
        oWrite.WriteLine("</ARRAY>" + Chr(13) + Chr(10))

        dsRays.Clear()
        dsRays.Dispose()
        dsRays = Nothing
        daRays.Dispose()
        daRays = Nothing
        MsgBox(TargFile + " created.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
    End Sub
    Public Sub FindWordProcessor()

        Dim intRC As Integer
        Dim GotWP As Boolean = False
        Dim GotMSWord As Boolean = False
        Dim rk As RegistryKey = Registry.ClassesRoot
        Dim keyobj As RegistryKey
        Try
            keyobj = rk.OpenSubKey("WordPerfect.PerfectScript")
            If Not keyobj Is Nothing Then
                GotWP = True
            End If
        Catch ex As Exception
            GotWP = False
        Finally
            Try
                keyobj.Close()
            Catch ex3 As Exception
            End Try
        End Try


        Try
            keyobj = rk.OpenSubKey("Word.Application")
            If Not keyobj Is Nothing Then
                GotMSWord = True
            End If
        Catch ex As Exception
            GotMSWord = False
        Finally
            Try
                keyobj.Close()
            Catch ex3 As Exception
            End Try
        End Try

        If GotWP And Not GotMSWord Then
            prefer_wp = True
        End If

        If prefer_wp Then
            wp2use = "WORDPERFECT"
        Else
            wp2use = "WINWORD"
        End If
    End Sub
    '*==========================================================================================================
    '*  Check Registry for DB Documentation
    '*    Parm1:  None.
    '*    Return:  True:  User can update DB Documentation
    '*             False:  User cannot update DB Documentation
    '*==========================================================================================================

    Public Function CheckDBDocumentation() As Boolean
        Return CheckPPSRegKey("Development\Documentation")
    End Function
    '*==========================================================================================================
    '*  Check PPS Registry SubKey: Only checks that key exists.
    '*    Parm1:  p_PPSKey.
    '*    Return:  True:  User can update DB Documentation
    '*             False:  User cannot update DB Documentation
    '*==========================================================================================================

    Public Function CheckPPSRegKey(ByRef p_PPSKEY As String) As Boolean
        'lparameters(p_PPSKey)
        Dim intRetCode, intHiveKey, intLenFileName, intRType, pintHandle As Integer
        Dim strPPSKey, strSubKey, strPPSSubKey, strFileName As String
        Dim bHaveKey As Boolean = False
        'local(bHaveDBUpdate)
        Dim intRC As Integer = 0
        If p_PPSKEY Is Nothing Then '"C" <> VarType(p_PPSKEY) Then
            Return False
        End If

        strPPSSubKey = Trim(IIf((Left(p_PPSKEY, 1) = "\"), (Right(p_PPSKEY, Len(p_PPSKEY) - 1)), p_PPSKEY))
        intHiveKey = HKEY_CURRENT_USER
        pintHandle = 0
        strPPSKey = "SOFTWARE\HABSOFT\PPS/EE\"
        bHaveKey = False

        'declare integer RegOpenKey in Win32API ;
        'integer nHKey, string  cSubKey, integer @nHandle
        'declare integer RegCloseKey in Win32API ;
        'integer nHKey

        strSubKey = strPPSKey + strPPSSubKey

        intRC = RegOpenKey(intHiveKey, strSubKey, pintHandle)
        bHaveKey = (intRC = ERROR_SUCCESS)
        Dim wc As Integer
        wc = RegCloseKey(pintHandle)
        Return bHaveKey
    End Function
    '*==========================================================================================================
    '*  Check Registry for Census
    '*    Parm1:  None.
    '*    Return:  True:  User uses Census module.
    '*             False:  User does not use Census module.
    '*==========================================================================================================

    Public Function CheckCensus() As Boolean
        Return CheckPPSRegKey("Modules\Census")
    End Function
    Public Enum eIOtype
        Create = 0
        Append = 1
    End Enum

    Public Enum eWline
        Wrt = False
        WrtLn = True
    End Enum

    Public Function StrToFile(ByVal Txt As String, ByVal FileName As String, Optional ByVal IOtype As Integer = 0, Optional ByVal wLine As Boolean = True) As Boolean
        Dim retval As Boolean
        Try
            Kill(FileName)
        Catch ex As Exception
        End Try
        If IOtype = eIOtype.Append Then
            Dim fs As New FileStream(FileName, FileMode.Append, FileAccess.Write)
            Dim s As New StreamWriter(fs)
            Try
                If wLine = eWline.Wrt Then
                    s.Write(Txt)
                Else
                    s.WriteLine(Txt)
                End If
                retval = True
            Catch ex As Exception
                retval = False
                If IOtype = eIOtype.Append Then
                    Dim fsb As New FileStream(FileName, FileMode.Create, FileAccess.Write)
                    Dim sb As New StreamWriter(fsb)
                    Try
                        If wLine = eWline.Wrt Then
                            sb.Write(Txt)
                        Else
                            sb.WriteLine(Txt)
                        End If
                        retval = True
                    Catch ex2 As Exception
                    End Try
                End If
            Finally
                s.Close()
            End Try
        Else
            Dim fs As New FileStream(FileName, FileMode.Create, FileAccess.Write)
            Dim s As New StreamWriter(fs)
            Try
                If wLine = eWline.Wrt Then
                    s.Write(Txt)
                Else
                    s.WriteLine(Txt)
                End If
                retval = True
            Catch ex As Exception
                retval = False
            Finally
                s.Close()
            End Try
        End If
        Return retval
    End Function

    Public Function xmltoarray(ByVal InString As String, ByVal RayName As String) As String
        'parameters(instring, rayname)
        Dim m_xmld As XmlDocument
        Dim m_nodelist As XmlNodeList
        Dim m_node As XmlNode

        m_xmld = New XmlDocument
        m_xmld.Load(InString)
        m_nodelist = m_xmld.SelectNodes("/ROW")
        Dim NodeKounter As Integer = 0
        For Each m_node In m_nodelist
            If RayName.ToUpper = "GROUPFORM.PRODUCTCODES" Then
                If NodeKounter = 0 Then
                    Dim ProductCodes(0)
                Else
                    ReDim Preserve ProductCodes(NodeKounter)
                End If
                ProductCodes(NodeKounter).ProcDescription = m_node.ChildNodes.Item(0).InnerText
                ProductCodes(NodeKounter).ProcCode = m_node.ChildNodes.Item(1).InnerText
                ProductCodes(NodeKounter).ProcProductCode = m_node.ChildNodes.Item(2).InnerText
                ProductCodes(NodeKounter).ProcModifer = m_node.ChildNodes.Item(3).InnerText
                ProductCodes(NodeKounter).ProcCharge = m_node.ChildNodes.Item(4).InnerText
                ProductCodes(NodeKounter).ProcID = m_node.ChildNodes.Item(5).InnerText
            ElseIf RayName.ToUpper = "REVPICKERFORM.POINTSTOPONDER" Then
            End If
        Next
        Return RayName
        '      Dim rayro, rayco, z, y As Integer
        '      Dim outstr, raytype, ret As String
        '      'If Type(RayName) = "U" Then
        '      '     public &rayname.[1,2]
        '      'End If
        '      If "" = InString Then
        '          ret = ""
        '      Else
        '          Dim oXmlDoc As Xml.XmlDocument
        '          oXmlDoc = CreateObject("MSXML2.DOMDocument")
        '          'strtofile(InString, addbs(sys(2023)) + "arraytmp.xml")
        '          oXmlDoc.Load(InString) '(addbs(sys(2023)) + "arraytmp.xml")
        '          Dim root As Xml.XmlNode
        '          root = oXmlDoc.DocumentElement.
        '          rayro = Val(root.getAttribute("ROWS"))
        '          rayco = Val(root.getAttribute("COLUMNS"))
        'declare &rayname.[rayro,rayco]
        '          For z = 1 To rayro
        '              For y = 1 To rayco
        '                  ColNode = root.ChildNodes(z - 1).ChildNodes(y - 1)
        '    do case
        '    case colnode.getAttribute("TYPE")='C'
        '      &rayname.[z,y]=colnode.text
        '    case colnode.getAttribute("TYPE")='N'
        '      &rayname.[z,y]=val(colnode.text)
        '    case colnode.getAttribute("TYPE")='L'
        '      &rayname.[z,y]=eval(colnode.text)
        '    case colnode.getAttribute("TYPE")='D'
        '      &rayname.[z,y]=ctod(colnode.text)
        '    case colnode.getAttribute("TYPE")='T'
        '      &rayname.[z,y]=ttod(colnode.text)
        '                      endcase()
        '  next
        '          Next
        '          oXmlDoc = ""
        '          release(oXmlDoc)
        '          Erase (addbs(sys(2023)) + "arraytmp.xml")
        '          ret = RayName
        '      End If
        '      Return ret
    End Function
    Public Function GetFileContents(ByVal FullPath As String, _
           Optional ByRef ErrInfo As String = "") As System.Array
        Dim fs As FileStream
        fs = New FileStream(FullPath, FileMode.Open)
        '
        ' Finding out the size of the file to be uploaded
        '
        Dim fi As FileInfo = New FileInfo(FullPath)
        Dim temp As Long = fi.Length
        Dim lung As Integer = Convert.ToInt32(temp)
        '
        ' Reading the content of the file into an array of bytes.
        '
        Dim picture As Byte() = New Byte(lung - 1) {}
        fs.Read(picture, 0, lung)
        fs.Close()
        Return picture
        'Dim strContents As String
        'Dim objReader As StreamReader
        'Dim BytContents() As Byte
        'Try
        '    FullPath = FullPath.Trim
        '    objReader = New StreamReader(FullPath)
        '    strContents = objReader.ReadToEnd()
        '    objReader.Close()
        '    BytContents = StringToBytes(strContents)
        '    Return BytContents
        'Catch Ex As Exception
        '    ErrInfo = Ex.Message
        'End Try
    End Function
    Public Function ConvertStringToByteArray(ByVal stringToConvert As String) As Byte()

        Return (New UnicodeEncoding).GetBytes(stringToConvert)

    End Function
    ' VB.NET to convert a string to a byte array
    Public Function StrToByteArray(ByVal str As String) As Byte()
        Dim encoding As New System.Text.ASCIIEncoding()
        Return encoding.GetBytes(str)
    End Function 'StrToByteArray
    Function StringToBytes(ByVal inString As String) As Byte()
        Dim TempBytes() As Byte
        Dim ia As Integer
        For ia = 0 To Len(inString) - 1
            ReDim Preserve TempBytes(ia)
            TempBytes(ia) = Asc(Mid(inString, ia + 1, 1))
        Next
        Return TempBytes
    End Function


    Public Function SaveTextToFile(ByVal strData As String, _
     ByVal FullPath As String, _
       Optional ByVal ErrInfo As String = "") As Boolean

        Dim Contents As String
        Dim bAns As Boolean = False
        Dim objReader As StreamWriter
        Try


            objReader = New StreamWriter(FullPath)
            objReader.Write(strData)
            objReader.Close()
            bAns = True
        Catch Ex As Exception
            ErrInfo = Ex.Message

        End Try
        Return bAns
    End Function
    Public Function GetMonthName(ByVal inDate As Date) As String
        Dim mName As String
        If DatePart(DateInterval.Month, inDate) = 1 Then
            mName = "January"
        ElseIf DatePart(DateInterval.Month, inDate) = 2 Then
            mName = "February"
        ElseIf DatePart(DateInterval.Month, inDate) = 3 Then
            mName = "March"
        ElseIf DatePart(DateInterval.Month, inDate) = 4 Then
            mName = "April"
        ElseIf DatePart(DateInterval.Month, inDate) = 5 Then
            mName = "May"
        ElseIf DatePart(DateInterval.Month, inDate) = 6 Then
            mName = "June"
        ElseIf DatePart(DateInterval.Month, inDate) = 7 Then
            mName = "July"
        ElseIf DatePart(DateInterval.Month, inDate) = 8 Then
            mName = "August"
        ElseIf DatePart(DateInterval.Month, inDate) = 9 Then
            mName = "September"
        ElseIf DatePart(DateInterval.Month, inDate) = 10 Then
            mName = "October"
        ElseIf DatePart(DateInterval.Month, inDate) = 11 Then
            mName = "November"
        ElseIf DatePart(DateInterval.Month, inDate) = 12 Then
            mName = "December"
        End If
        Return mName
    End Function

    Public Sub FormatGsel(ByRef cTable As String, ByRef GC As GSel)
        'Define Local Variables
        '----------------------
        Dim ButtonCount As Integer = 0
        Dim ratio As Double = 0.0

        With GC
            'Determine the number of Buttons the Gsel has
            '--------------------------------------------
            If .HasInsert Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasEdit Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasDelete Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasOptions Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasCustom Then
                ButtonCount = ButtonCount + 1
            End If

            'Define the size of the various Gsel controls
            '--------------------------------------------
            .DataGrid.Width = GC.Width - 4 '1
            .DataGrid.Height = GC.Height - (.gInsert.Height + 5)
            .gInsert.Top = .DataGrid.Top + .DataGrid.Height
            .gEdit.Top = .DataGrid.Top + .DataGrid.Height
            .gDelete.Top = .DataGrid.Top + .DataGrid.Height
            .gOptions.Top = .DataGrid.Top + .DataGrid.Height
            .gCustom.Top = .DataGrid.Top + .DataGrid.Height
            .gOK.Top = .DataGrid.Top + .DataGrid.Height
            .gCancel.Top = .DataGrid.Top + .DataGrid.Height
            ratio = (100 / ButtonCount) * 0.01
            If .HasInsert Then
                .gInsert.Width = .DataGrid.Width * ratio
                .gInsert.Left = .DataGrid.Left
                If .HasEdit Then
                    .gEdit.Width = .DataGrid.Width * ratio
                    .gEdit.Left = .gInsert.Left + .gInsert.Width
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .gEdit.Left + .gEdit.Width
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gEdit.Left + .gEdit.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gEdit.Left + .gEdit.Width
                            End If
                        End If
                    End If
                Else
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .gInsert.Left + .gInsert.Width
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gInsert.Left + .gInsert.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gInsert.Left + .gInsert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If .HasEdit Then
                    .gEdit.Width = .DataGrid.Width * ratio
                    .gEdit.Left = .DataGrid.Left
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .gEdit.Left + .gEdit.Width
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gEdit.Left + .gEdit.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gEdit.Left + .gEdit.Width
                            End If
                        End If
                    End If
                Else
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .DataGrid.Left
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .DataGrid.Left
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .DataGrid.Left
                            End If
                        End If
                    End If
                End If
            End If
            .gOK.Width = .DataGrid.Width * 0.5
            .gCancel.Width = .gOK.Width
            .gOK.Left = .DataGrid.Left
            .gCancel.Left = .gOK.Left + .gOK.Width
            .gInsert.Visible = .HasInsert
            .gEdit.Visible = .HasEdit
            .gDelete.Visible = .HasDelete
            .gOptions.Visible = .HasOptions
            .gCustom.Visible = .HasCustom
            .gOK.Visible = False
            .gCancel.Visible = False
            .gInsert.Enabled = permitted(cTable, "Insert")
            .gEdit.Enabled = permitted(cTable, "Update")
            .gDelete.Enabled = permitted(cTable, "Delete")
        End With
    End Sub

    Public Sub ActionOnInitDataSet(ByRef DS As DataSet, ByVal RowDex As Integer)
        'Determine the type of each column in the dataset
        'and set it to the proper initial value
        '------------------------------------------------
        Dim z As Integer
        For z = 0 To DS.Tables(0).Columns.Count - 1
            If DS.Tables(0).Columns(z).DataType.Name = "String" Then
                DS.Tables(0).Rows(RowDex)(z) = ""
            ElseIf DS.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                   DS.Tables(0).Columns(z).DataType.Name = "Double" Or _
                   DS.Tables(0).Columns(z).DataType.Name = "Single" Then
                DS.Tables(0).Rows(RowDex)(z) = 0
            ElseIf DS.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                DS.Tables(0).Rows(RowDex)(z) = False
            ElseIf DS.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                DS.Tables(0).Rows(RowDex)(z) = #1/1/1900#
            Else
                MsgBox("Unhandled datatype in Gsel Insert:  " + DS.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid2 Insert")
            End If
        Next
    End Sub

End Module
