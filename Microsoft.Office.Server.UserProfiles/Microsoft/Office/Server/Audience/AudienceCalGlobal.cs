using System;

namespace Microsoft.Office.Server.Audience;

internal class AudienceCalGlobal
{
	internal static string ORGLE_Job_Start = "Orgle_Job_Start";

	internal static string ORGLE_GetOrgleListAll = "Orgle_GetOrgleListAll";

	internal static string ORGLE_Job_End = "Orgle_Job_End";

	internal static string ORGLE_RunOrgleRules = "Orgle_RunOrgleRules";

	internal static string ORGLE_Job_Continue = "Orgle_Job_Continue";

	internal static string ORGLE_Job_ErrorLog = "Orgle_Job_ErrorLog";

	internal static string ORGLE_Job_Stop = "Orgle_Job_Stop";

	internal static string ORGLE_job_Lock = "Orgle_job_Lock";

	internal static string ORGLE_job_UnLock = "Orgle_job_UnLock";

	internal static int START_FLAG = 1;

	internal static int STOP_FLAG = 0;

	internal static int FULLCRAWL_FLAG = 1;

	internal static int INCRECRAWL_FLAG = 0;

	internal static string AUDIENCE_ALLUSER = "All Portal users";

	internal static int SQLCOMMAND_TIMEOUT = 1000000000;

	internal static int AUDIENCE_LOCKED = -70;

	internal static int MaximumDays_ADImport = 4;

	internal static int MaximumDays_AudienceCalculation = 4;

	internal static string ADPROPERTY_MEMBER = "member";

	internal static string ADPROPERTY_SID = "objectSID";

	internal static string ADPROPERTY_CLASSSCHEMA_GROUP = "group";

	internal static string ADPROPERTY_CLASSSCHEMA_USER = "user";

	internal static int ERROR_START = 1;

	internal static int ERROR_ADIMPORT = 2;

	internal static int ERROR_STARTJOB_LOCK = 3;

	internal static int ERROR_FINISH = 4;

	internal static int ERROR_CANCEL = 5;

	internal static int ERROR_CALCULATION_LOCK = 6;

	internal static int ERROR_CALCULATION_ADRULES = 6;

	internal static int ERROR_CALCULATION_RULE = 7;

	internal static int ERROR_CALCULATION_ENDLOCK = 8;

	internal static int ERROR_AD = 9;

	internal static bool OverWaitingPeriod(DateTime LastStartTime, int MaximumWaitDays)
	{
		DateTime now = DateTime.Now;
		if (now.AddDays(MaximumWaitDays) >= now)
		{
			return true;
		}
		return false;
	}
}
