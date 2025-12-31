using System;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class SPSUserUtils
{
	internal static bool AreLoginNamesEqual(string spuser1LoginName, string spuser2LoginName)
	{
		if (string.IsNullOrEmpty(spuser1LoginName))
		{
			throw new ArgumentNullException("spuser1LoginName");
		}
		if (string.IsNullOrEmpty(spuser2LoginName))
		{
			throw new ArgumentNullException("spuser2LoginName");
		}
		string a = UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(spuser1LoginName);
		string b = UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(spuser2LoginName);
		return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
	}

	internal static string GetSiteOwnerLoginName(Guid siteId, SPUserToken tokenToCreateSPSite)
	{
		string userLoginName = string.Empty;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteId, tokenToCreateSPSite);
			SPUser owner = sPSite.Owner;
			userLoginName = owner.LoginName;
		});
		return userLoginName;
	}
}
