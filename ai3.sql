select 
rtrim(CLIENTS.FNAME)+rtrim(' '+CLIENTS.MNAME)+' '+rtrim(CLIENTS.LNAME) as clifull, 
case when (select top 1 a3.ai_key from ai_injur as a3 join ai as a2 on A2.AI_KEY = A3.AI_KEY and a2.client_key=ai.client_key where 0=0 and  
  case when a2.ddate<ai.ddate then 1 else 
    case when a2.ddate>ai.ddate then 0 else
      case when a2.ai_key<ai.ai_key then 1 else 
        case when a2.ai_key>ai.ai_key then 0 else
          case when a3.bodypart<ai_injur.bodypart then 1 else 
            case when a3.bodypart>ai_injur.bodypart then 0 else 
              case when a3.injury_key<ai_injur.injury_key then 1 else 0 
              end 
            end
          end
        end
      end
    end
  end = 1 ) 
is null then 'YES' else 'NO' end as FstAiOfCli,
case when (select top 1 ai_injur.ai_key from ai_injur as a3 join ai as a2 on A2.AI_KEY = A3.AI_KEY and a2.client_key=ai.client_key where 0=0 and 
  case when a2.ddate<ai.ddate then 1 else 
    case when a2.ddate>ai.ddate then 0 else
      case when a2.ai_key<ai.ai_key then 1 else 
        case when a2.ai_key>ai.ai_key then 0 else
          case when a3.bodypart<ai_injur.bodypart then 1 else 
            case when a3.bodypart>ai_injur.bodypart then 0 else 
              case when a3.injury_key<ai_injur.injury_key then 1 else 0 
              end 
            end
          end
        end
      end
    end
  end = 1
) is null then 'YES' else 'NO' end as FstAiInjurOfAI,

-- case when ai.ai_key=(
-- 
-- select top 1 a2.ai_key from AI as a2
-- WHERE CLIENTS.IS_CURRENT=1 and A2.CLIENT_KEY = CLIENTS.CLIENT_KEY AND 0=0 
-- ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.CLIENTNO, AI.DDATE
-- 
-- )   
-- and ai_injur.injur_key=(select top 1 a2.injur_key from AI_INJUR as a2 WHERE 
-- CLIENTS.IS_CURRENT=1 and A2.AI_KEY = AI.AI_KEY ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.CLIENTNO, AI.DDATE) 
-- then 'YES' else 'NO' end as FstAiOfCli,

-- case when ai_injur.ai_key=(select top 1 a2.ai_key from AI_INJUR as a2 
-- WHERE CLIENTS.IS_CURRENT=1 and A2.AI_KEY = AI.AI_KEY AND 0=0
-- ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.CLIENTNO, AI.DDATE) 
-- then 'YES' else 'NO' end as FstAiInjurOfAI,

SYSINFO.AGENCYNAME, CLIENTS.FNAME, CLIENTS.MNAME, CLIENTS.LNAME, CLIENTS.CLIENTNO, AI.DDATE, RTRIM(AI.WITFIRST + ' ' + AI.WITLAST) AS WHITNESS,AI.DOCTOR, AI.NURSE, case when AI.TOLDPARENT=1 then 'Yes' else 'No' end as TOLDPARENT, case when AI.TOLDADVOCA=1 then 'Yes' else 'No' end as TOLDADVOCA, AI.SUBLOCATIO, AI.ACCOUNT, substring(CONVERT(nvarchar(30), AI.T_TIME,100),12,7) AS TTIME, AI.LOCATION, AI.NATURE, rtrim(AI.AGGFIRST + ' '+ AI.AGGLAST) as AGGRESSOR, AI.PLACE, rtrim(AI.REPOBYFIRS+ ' ' + AI.REPOBYLAST) as RPTBY, AI.RESPONSE, AI.TPM, AI.DNNOTES, AI_INJUR.BODYPART, AI_INJUR.SEVERITY, AI_INJUR.INJURYTYPE, AI_INJUR.AI_KEY, AI_INJUR.INJURY_KEY
FROM SYSINFO, AI_INJUR LEFT OUTER JOIN AI ON AI.AI_KEY = AI_INJUR.AI_KEY LEFT OUTER JOIN CLIENTS ON AI.CLIENT_KEY = CLIENTS.CLIENT_KEY WHERE 0=0 


UNION ALL select rtrim(CLIENTS.FNAME)+rtrim(' '+CLIENTS.MNAME)+' '+rtrim(CLIENTS.LNAME) as clifull, 

-- case when ai.ai_key=(select top 1 a2.ai_key from AI as a2
-- WHERE CLIENTS.IS_CURRENT=1 and A2.CLIENT_KEY = CLIENTS.CLIENT_KEY AND 0=0 
-- ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.CLIENTNO, AI.DDATE) 
-- then 'YES' else 'NO' end as FstAiOfCli,
case when (select top 1 a2.ai_key from ai as a2 where 0=0 and a2.client_key=ai.client_key and (a2.ddate<ai.ddate or (a2.ddate=ai.ddate and a2.ai_key<ai.ai_key))) is null then 'YES' else 'NO' end as FstAiOfCli,
'YES' as FstAiInjurOfAI,

SYSINFO.AGENCYNAME, CLIENTS.FNAME, CLIENTS.MNAME, CLIENTS.LNAME, CLIENTS.CLIENTNO, AI.DDATE, RTRIM(AI.WITFIRST + ' ' + AI.WITLAST) AS WHITNESS, AI.DOCTOR, AI.NURSE, case when AI.TOLDPARENT=1 then 'Yes' else 'No'end as TOLDPARENT, case when AI.TOLDADVOCA=1 then 'Yes' else 'No' end as TOLDADVOCA, AI.SUBLOCATIO, AI.ACCOUNT, substring(CONVERT(nvarchar(30), AI.T_TIME,100),12,7) AS TTIME, AI.LOCATION, AI.NATURE, rtrim(AI.AGGFIRST + ' '+ AI.AGGLAST) as AGGRESSOR, AI.PLACE, rtrim(AI.REPOBYFIRS+ ' ' + AI.REPOBYLAST) as RPTBY, AI.RESPONSE, AI.TPM, AI.DNNOTES, 'none' as BODYPART, 'none' AS SEVERITY, 'none' AS INJURYTYPE, AI.AI_KEY, 0 as injury_key FROM SYSINFO, AI LEFT OUTER JOIN AI_INJUR ON AI.AI_KEY = AI_INJUR.AI_KEY LEFT OUTER JOIN CLIENTS ON AI.CLIENT_KEY = CLIENTS.CLIENT_KEY WHERE 0=0 AND AI_INJUR.AI_KEY IS NULL 

--ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.CLIENTNO, AI.DDATE, ai.ai_key, ai_injur.severity, ai_injur.injury_key


--UNION ALL select SYSINFO.AGENCYNAME, CLIENTS.FNAME, CLIENTS.MNAME, CLIENTS.LNAME, CLIENTS.CLIENTNO, AI.DDATE, RTRIM(AI.WITFIRST + ' ' + AI.WITLAST) AS WHITNESS, AI.DOCTOR, AI.NURSE, case when AI.TOLDPARENT=1 then 'Yes' else 'No'end as TOLDPARENT, case when AI.TOLDADVOCA=1 then 'Yes' else 'No' end as TOLDADVOCA, AI.SUBLOCATIO, AI.ACCOUNT, substring(CONVERT(nvarchar(30), AI.T_TIME,100),12,7) AS TTIME, AI.LOCATION, AI.NATURE, rtrim(AI.AGGFIRST + ' '+ AI.AGGLAST) as AGGRESSOR, AI.PLACE, rtrim(AI.REPOBYFIRS+ ' ' + AI.REPOBYLAST) as RPTBY, AI.RESPONSE, AI.TPM, AI.DNNOTES, 'none' as BODYPART, 'none' AS SEVERITY, 'none' AS INJURYTYPE, AI.AI_KEY, AI.DDATE FROM SYSINFO, AI LEFT OUTER JOIN AI_INJUR ON AI.AI_KEY = AI_INJUR.AI_KEY LEFT OUTER JOIN CLIENTS ON AI.CLIENT_KEY = CLIENTS.CLIENT_KEY WHERE 0=0 AND AI_INJUR.AI_KEY IS NULL
--ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.CLIENTNO, AI.DDATE

--ORDER BY 'PPSORDERBY'

--select substring(CONVERT(nvarchar(30), GETDATE(),100),12,7) AS test  

--WHERE CLIENTS.IS_CURRENT=1 

-- SELECT TOP 1000000000 
-- rtrim(staff.ffirst)+' '+rtrim(staff.llast) as respfull, case when Objectiv.obj_key=(select top 1 s2.obj_key from OBJECTIV as s2 LEFT OUTER JOIN STAFF ON S2.RESP_KEY = STAFF.STAFF_KEY LEFT OUTER JOIN CLIENTS ON S2.CLIENT_KEY = CLIENTS.CLIENT_KEY  where s2.resp_key=objectiv.resp_key order by 'PPSORDERBY') then 'YES' else 'NO' end as FstOfStaff
-- , 'refertoobj' as refertoobj,'rptname' as rptname, SYSINFO.AGENCYNAME, CLIENTS.FNAME, CLIENTS.MNAME, CLIENTS.LNAME, STAFF.LLAST, STAFF.FFIRST, OBJECTIV.OBJNO, OBJECTIV.PROGTITLE, CONVERT(CHAR(10),OBJECTIV.STARTDATE,110) as STARTDATE , round(CASE WHEN OBJECTIV.USEBASELIN=0 THEN (SELECT TOP 1 ENDEDAT FROM SESSIONS WHERE SESSIONS.OBJ_KEY=OBJECTIV.OBJ_KEY ORDER BY DDATE) ELSE OBJECTIV.BASESTEP END,1) AS STARTSTEP, str((SELECT TOP 1 round(ENDEDAT,1) FROM SESSIONS           WHERE SESSIONS.OBJ_KEY=OBJECTIV.OBJ_KEY ORDER BY DDATE DESC),8,2) AS ATSTEP, CONVERT(CHAR(10),OBJECTIV.TARGET,110) as TARGET, OBJECTIV.PROGSTEPSCOUNT FROM SYSINFO, OBJECTIV LEFT OUTER JOIN STAFF ON OBJECTIV.RESP_KEY = STAFF.STAFF_KEY LEFT OUTER JOIN CLIENTS ON OBJECTIV.CLIENT_KEY = CLIENTS.CLIENT_KEY WHERE 0=0 order by 'PPSORDERBY'
