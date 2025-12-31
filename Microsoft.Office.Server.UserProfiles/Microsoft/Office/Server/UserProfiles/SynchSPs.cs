using System;
using System.Security.Principal;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.UserProfiles;

internal class SynchSPs
{
	internal const string sprocUS_GetChangedProfiles = "profilesynch_US_GetChangedProfiles";

	internal const string sprocUS_GetChangedLanguageAndRegionProfiles = "profilesynch_US_GetChangedLanguageAndRegionProfiles";

	internal const int k_nSynchBatchSize = 10;

	internal static byte[] GetSidParamValue(SPUser user)
	{
		if (user == null)
		{
			return null;
		}
		if (string.IsNullOrEmpty(user.LoginName))
		{
			return null;
		}
		try
		{
			if (UserProfile.IsWindowsAccountName(user.LoginName))
			{
				return user.RawSid;
			}
			if (SPClaimProviderManager.IsEncodedClaim(user.LoginName))
			{
				try
				{
					SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(user.LoginName);
					SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
					if (issuerType == SPOriginalIssuerType.Windows)
					{
						SecurityIdentifier securityIdentifierFromClaim = SPActiveDirectoryClaimProvider.GetSecurityIdentifierFromClaim(sPClaim);
						if (securityIdentifierFromClaim == null)
						{
							return null;
						}
						byte[] array = new byte[securityIdentifierFromClaim.BinaryLength];
						securityIdentifierFromClaim.GetBinaryForm(array, 0);
						return array;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1731294062u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfSynch: Can't resolve SID for user {0}, exception: {1}", user.LoginName, ex.ToString());
				}
				if (user.GetBinaryId() != null)
				{
					return user.GetBinaryId();
				}
				return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromNonWindowsAccount(user.LoginName);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1719155065u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfSynch: Can't resolve SID for user {0}, exception: {1}", user.LoginName, ex2.ToString());
		}
		return new UTF8Encoding().GetBytes(user.LoginName);
	}
}
