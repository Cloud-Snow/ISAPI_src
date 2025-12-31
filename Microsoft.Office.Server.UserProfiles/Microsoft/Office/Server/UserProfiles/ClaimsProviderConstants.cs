using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Contains reserved names for the claims authentication membership providers.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ClaimsProviderConstants
{
	internal static string strClaimsAuthRoleProviderName => "c";

	internal static string strClaimsAuthMembershipProviderName => "i";

	public static string Forms => "Forms";

	public static string Windows => "Windows";

	public static string Trusted => "Trusted";

	public ClaimsProviderConstants()
	{
	}
}
