using System;
using System.Globalization;
using System.Web;

namespace Microsoft.Office.Server.WebControls.UserProfileHelper;

internal class AdminUIGlobal
{
	public enum ScheduleTaskStatus
	{
		Ready,
		Running,
		NotScheduled,
		Disabled,
		Unknown
	}

	public const string strActiveDSName = "redmond-ad";

	public const string strMainPage = "ProfMngr.aspx";

	public const string strSelectUserPage = "SetDSMain.aspx";

	public const string strSetAccountPage = "SetImportAccount.aspx";

	public const string strSchedulePage = "Schedule.aspx";

	public const string strStatusPage = "ImportStatus.aspx";

	public const string strFederationExpPage = "SiteOperationRefuse.aspx";

	public const string strSiteAdminMain = "Default.aspx";

	public const string strSetImportPage = "SetImport.aspx";

	public const string strMgrPropertyPage = "MgrProperty.aspx";

	public const string strMgrDSServerPage = "MgrDSServer.aspx";

	public const string strEditDSServerPage = "EditDSServer.aspx";

	public const string strEditPropertyPage = "EditProperty.aspx";

	public const string strEditSectionPage = "EditSection.aspx";

	public const string strEditLinkPage = "EditLink.aspx";

	public const string strManageLinksPage = "ManageLinks.aspx";

	public const string strManageSubtypesPage = "ManageSubtypes.aspx";

	public const string strEditConnectionFiltersPage = "EditConnectionFilters.aspx";

	public const string strManageUserProfileApplicationPage = "ManageUserProfileServiceApplication.aspx?";

	public const string QueryString_MgrPropertyMoveFocus = "MoveFocus";

	public const string QueryString_ErrTitle = "ErrTitle";

	public const string QueryString_ErrText = "ErrText";

	public const string strTitleIconFileName = "Settings.gif";

	public const string strErrorIconFileName = "ERROR.gif";

	public const string FullImportTaskName = "UserImport_Full";

	public const string IncrementalImportTaskName = "UserImport_Incremental";

	public const string strSrchAdminLogViewer = "logviewer.aspx";

	public const string SRCH_PRJ_PROFILE_IMPORT = "ProfileImport";

	public const string strIncrementaScript = "csinccrawl.vbs";

	public const string strFullScript = "csfullcrawl.vbs";

	public static bool IsIncremental(int nType)
	{
		if (2 != nType)
		{
			return 3 == nType;
		}
		return true;
	}

	public static bool IsDateTimeValid(object dt)
	{
		if (dt == null || Convert.IsDBNull(dt))
		{
			return false;
		}
		return ((DateTime)dt).Year > 1753;
	}

	public static string ToStringWithNumberFormat(object a, Microsoft.Office.Server.SiteContext si, int nNumberDecimalDigits)
	{
		string empty = string.Empty;
		Type type = a.GetType();
		string text = "N";
		NumberFormatInfo numberFormatInfo = (NumberFormatInfo)si.SiteCulture.NumberFormat.Clone();
		numberFormatInfo.NumberDecimalDigits = nNumberDecimalDigits;
		if (typeof(short) == type)
		{
			return ((short)a).ToString(text, numberFormatInfo);
		}
		if (typeof(int) == type)
		{
			return ((int)a).ToString(text, numberFormatInfo);
		}
		if (typeof(long) == type)
		{
			return ((long)a).ToString(text, numberFormatInfo);
		}
		if (typeof(double) == type)
		{
			return ((double)a).ToString(text, numberFormatInfo);
		}
		if (typeof(float) == type)
		{
			return ((float)a).ToString(text, numberFormatInfo);
		}
		return a.ToString();
	}

	public static string GetFullyQualifiedTaskname(string TaskName, string SiteID)
	{
		return TaskName + "_" + SiteID;
	}

	internal static bool IsAudienceOrProfileSchedule(string taskName)
	{
		if (!taskName.StartsWith("UserImport_Full") && !taskName.StartsWith("UserImport_Incremental"))
		{
			return taskName.StartsWith("Audience_Compile");
		}
		return true;
	}

	public static ScheduleTaskStatus GetScheduldTaskStatusFromInt(int nStatus)
	{
		ScheduleTaskStatus result = ScheduleTaskStatus.Unknown;
		switch (nStatus)
		{
		case 267013:
			result = ScheduleTaskStatus.NotScheduled;
			break;
		case 267008:
			result = ScheduleTaskStatus.Ready;
			break;
		case 267009:
			result = ScheduleTaskStatus.Running;
			break;
		case 267010:
			result = ScheduleTaskStatus.Disabled;
			break;
		}
		return result;
	}

	public static string GetString(string aString, bool fHttpEncode)
	{
		if (aString == null)
		{
			return "";
		}
		if (!fHttpEncode)
		{
			return aString;
		}
		return HttpUtility.HtmlEncode(aString);
	}

	public static string GetString(string aString)
	{
		return GetString(aString, fHttpEncode: true);
	}
}
