using System;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Audience;

internal class AudienceGlobal
{
	internal const string AudienceTypeSeparator = ";;";

	internal const char GlobalAudienceSeparator = ',';

	internal const string DLSeparator = "\n";

	internal const char SharePointGroupSeparator = ',';

	internal const string targetFieldId = "61cbb965-1e04-4273-b658-eedaa662f48d";

	internal const string targetFieldType = "TargetTo";

	internal const string targetFieldInternalName = "TargetTo";

	internal static string ORGLE_GetOrgleList = "Orgle_GetOrgleList";

	internal static string ORGLE_AddRemoveOrgleName = "Orgle_AddRemoveOrgleName";

	internal static string ORGLE_RemoveOrgle = "Orgle_RemoveOrgle";

	internal static string ORGLE_UpdateOrgleName = "Orgle_UpdateOrgleName";

	internal static string ORGLE_GetOrgleOperatorList = "Orgle_GetOrgleOperatorList";

	internal static string ORGLE_GetOrgleRules = "Orgle_GetOrgleRules";

	internal static string ORGLE_UpdateOrgleRules = "Orgle_UpdateOrgleRules";

	internal static string ORGLE_GetOrgleMembers = "Orgle_GetOrgleMembers";

	internal static string ORGLE_GetUserOrgleList = "Orgle_GetUserOrgleList";

	internal static string ORGLE_GetOrgleNamesFromIDs = "Orgle_GetOrgleNamesFromIDs";

	internal static string ORGLE_GetOverallStats = "Orgle_GetOverallStats";

	internal static string ORGLE_GetEveryoneString = "Orgle_GetEveryoneString";

	internal static string ORGLE_GetOrgleDetail = "Orgle_GetOrgleDetail";

	internal static string ORGLE_MemberOfAudience = "Orgle_MemberOfAudience";

	internal static string ORGLE_MemberOfAudienceByName = "Orgle_MemberOfAudienceByName";

	internal static string Audience_SearchAudienceAndDL = "Audience_SearchAudienceAndDL";

	internal static string Audience_Search = "proc_Profile_SearchAudience";

	internal static string Audience_Resolve = "proc_Profile_ResolveAudience";

	internal static string ADPROPERTY_MEMBER = "member";

	internal static string ADPROPERTY_SID = "objectSID";

	internal static string ADPROPERTY_CLASSSCHEMA_GROUP = "group";

	internal static string ADPROPERTY_CLASSSCHEMA_USER = "user";

	internal static string DL = "DL";

	internal static string EVERYONEUNDER = "Everyone";

	internal static string ACCOUNTNAME = "AccountName";

	internal static string MANAGER = "Manager";

	internal static string DLEVERYONEUNDER_DATATYPE = "string";

	internal static string EVERYONEUNDER_OPERATOR = "ReportsUnder";

	internal static string BELONGSTODL_OPERATOR = "Memberof";

	internal static string CONTAINS_OPERATOR = "Contains";

	internal static string DATATYPENAME_HTML = "HTML";

	internal static string PROPERTYNAME_ADGUID = "ADGuid";

	internal static string PROPERTYNAME_USERPROFILE_GUID = "UserProfile_GUID";

	internal static string PROPERTYNAME_SID = "SID";

	internal static string PROPERTYNAME_DIRECTREPORTS = "DirectReports";

	internal static string PROPERTYNAME_QUICKLINKS = "QuickLinks";

	internal static int MAX_NVARCHAR_LENGTH = 3600;

	internal static string AUDIENCEGUID_EVERYONE = "00000000-0000-0000-0000-000000000000";

	internal static string AUDIENCENAME_EVERYONE = "All Portal Users";

	internal static string GROUPOPERATOR_OR_DISPLAY = "OR";

	internal static string GROUPOPERATOR_AND_DISPLAY = "AND";

	internal static DateTime SQLMinDateTime = new DateTime(1753, 1, 1);

	internal static DateTime SQLMaxDateTime = new DateTime(9999, 12, 31);

	internal static int MAX_AUDIENCENAMELEN = 50;

	internal static int MAX_AUDIENCEDESCRIPTIONLEN = 250;

	internal static int MAX_OWNERACCOUNTNAMELEN = 400;

	internal static int MAX_AUDIENCERULECOMPONENTS = 18;

	internal static int MAX_AUDIENCERULENESTLEVELS = 3;

	internal static int DEFAULT_MAXTIMEOUT_THRESHOLD = 1440;

	internal static string GetCollation(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (HttpContext.Current != null)
		{
			return ServerApplication.rgsCollationNames[SPControl.GetContextWeb(HttpContext.Current).RegionalSettings.Collation];
		}
		return ServerApplication.rgsCollationNames[userProfileApplicationProxy.DefaultCollationId];
	}

	internal static void CanAccess(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (!userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageAudiences))
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_AudienceGlobal_cs5"));
		}
	}

	public static string TrimSpace(string InputString)
	{
		return InputString?.Trim();
	}

	public static string VerifyAudienceName(string AudienceName)
	{
		if (AudienceName == null)
		{
			throw new AudienceArgumentException(StringResourceManager.GetString("Exception_AudienceGlobal_cs0"));
		}
		string text = TrimSpace(AudienceName);
		if (text.Length == 0)
		{
			throw new AudienceArgumentException(StringResourceManager.GetString("Exception_AudienceGlobal_cs0"));
		}
		if (text.Length > MAX_AUDIENCENAMELEN)
		{
			throw new AudienceNameDescriptionLengthException(StringResourceManager.GetString("Exception_AudienceGlobal_cs1"));
		}
		return text;
	}

	public static string VerifyAudienceDescription(string AudienceDescription)
	{
		string text = null;
		if (AudienceDescription != null)
		{
			text = TrimSpace(AudienceDescription);
			if (text.Length > MAX_AUDIENCEDESCRIPTIONLEN)
			{
				throw new AudienceNameDescriptionLengthException(StringResourceManager.GetString("Exception_AudienceGlobal_cs2"));
			}
		}
		return text;
	}

	public static string VerifyOwnerAccountName(string OwnerAccountName)
	{
		string text = null;
		if (OwnerAccountName != null)
		{
			text = TrimSpace(OwnerAccountName);
			if (text.Length > MAX_OWNERACCOUNTNAMELEN)
			{
				throw new AudienceOwnerAccountNameLengthException(StringResourceManager.GetString("Exception_AudienceGlobal_cs3"));
			}
		}
		return text;
	}
}
