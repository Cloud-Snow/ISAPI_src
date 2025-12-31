using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Claims;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPClaimValueTypes
{
	public static bool Equals(string claimValueTypeOne, string claimValueTypeTwo)
	{
		bool flag = false;
		if (claimValueTypeOne == null)
		{
			throw new ArgumentNullException("claimValueTypeOne");
		}
		if (claimValueTypeTwo == null)
		{
			throw new ArgumentNullException("claimValueTypeTwo");
		}
		return string.Equals(claimValueTypeOne, claimValueTypeTwo, StringComparison.Ordinal);
	}
}
