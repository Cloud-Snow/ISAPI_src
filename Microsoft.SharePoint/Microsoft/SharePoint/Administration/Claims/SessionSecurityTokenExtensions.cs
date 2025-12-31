using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.Tokens;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.Claims;

internal static class SessionSecurityTokenExtensions
{
	internal static Claim GetSingleClaim(this SessionSecurityToken sessionToken, string claimType)
	{
		Claim result = null;
		if (sessionToken == null)
		{
			ULS.SendTraceTag(6113477u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Token Cache: Token is not SessionSecurityToken.");
		}
		else if (sessionToken.ClaimsPrincipal == null)
		{
			ULS.SendTraceTag(6113478u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Token Cache: Claims principal is null on session token.");
		}
		else if (sessionToken.ClaimsPrincipal.Identities == null)
		{
			ULS.SendTraceTag(6113479u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Token Cache: Claims identity is null on session token.");
		}
		else if (sessionToken.ClaimsPrincipal.Identities.Count == 0)
		{
			ULS.SendTraceTag(6113480u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Token Cache: No claims identity on session token.");
		}
		else if ((result = sessionToken.ClaimsPrincipal.Identities[0].Claims.GetSingleClaim(claimType)) == null)
		{
			ULS.SendTraceTag(6113481u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Token Cache: No claim matching claim type. ClaimType: '{0}'.", claimType);
		}
		else
		{
			ULS.SendTraceTag(6113482u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Token Cache: Got claim matching claim type. ClaimType: '{0}'.", claimType);
		}
		return result;
	}
}
