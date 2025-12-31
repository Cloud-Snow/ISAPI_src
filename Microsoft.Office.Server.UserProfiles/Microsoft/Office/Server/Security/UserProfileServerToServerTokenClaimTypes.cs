using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Security;

internal static class UserProfileServerToServerTokenClaimTypes
{
	internal const string ShortSmtp = "smtp";

	internal const string ShortSip = "sip";

	internal const string ShortNameId = "nameid";

	internal const string ShortUpn = "upn";

	internal const string ShortNameIdIssuer = "nii";

	internal const string OnPremSecurityIdentifier = "onprem_sid";

	internal static string SMTP => SPClaimTypes.SMTP;

	internal static string SIP => SPClaimTypes.SIP;

	internal static string NameId => SPClaimTypes.NameId;

	internal static string UPN => SPClaimTypes.UserPrincipalName;
}
