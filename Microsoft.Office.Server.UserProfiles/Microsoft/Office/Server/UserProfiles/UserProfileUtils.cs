using System;
using System.Security.Principal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.UserProfiles;

internal static class UserProfileUtils
{
	internal static string GetEveryoneInMyOrgLoginName(SPWeb web)
	{
		if (web.Site.WebApplication.UseClaimsAuthentication)
		{
			Uri context = new Uri(web.Url);
			SPClaimProviderOperationOptions mode = SPClaimProviderOperationOptions.None;
			SPAllUsersClaimArguments arguments = new SPAllUsersClaimArguments(context, authenticatedUsers: true, includeShareByEmailGuestUsers: false);
			SPClaim sPClaim = SPClaimProviderOperations.CreateClaim(context, mode, null, arguments);
			if (sPClaim != null)
			{
				ULS.SendTraceTag(6890652u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Found a claim for all users except for guest users.");
				return SPClaimProviderManager.Local.EncodeClaim(sPClaim);
			}
		}
		return GetAllUsersLoginName(web);
	}

	internal static string GetAllUsersLoginName(SPWeb web)
	{
		if (web.Site.WebApplication.UseClaimsAuthentication)
		{
			SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
			return SPClaimProviderManager.Local.EncodeClaim(claim);
		}
		return new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
	}
}
