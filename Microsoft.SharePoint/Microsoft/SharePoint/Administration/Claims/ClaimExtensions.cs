using System;
using System.Globalization;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.Claims;

internal static class ClaimExtensions
{
	internal static SPClaim CreateSPClaim(this Claim self)
	{
		return new SPClaim(self.ClaimType, self.Value, self.ValueType, self.OriginalIssuer);
	}

	internal static Claim Clone(this Claim self, string originalIssuer)
	{
		Claim claim = new Claim(self.ClaimType, self.Value, self.ValueType, self.Issuer, originalIssuer);
		foreach (string key in self.Properties.Keys)
		{
			claim.Properties.Add(key, self.Properties[key]);
		}
		return claim;
	}

	internal static bool TryGetValueAsFileTimeUtc(this Claim claim, out DateTime? dateTimeUtc)
	{
		dateTimeUtc = null;
		bool flag = false;
		long result = 0L;
		if (string.IsNullOrEmpty(claim.Value))
		{
			ULS.SendTraceTag(6113473u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryGetValueAsFileTimeUtc: Claim value was null or empty. Value: '{0}'.", claim.Value ?? "Null");
			flag = false;
		}
		else if (!long.TryParse(claim.Value, out result))
		{
			ULS.SendTraceTag(6113474u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryGetValueAsFileTimeUtc: Failed to parse the value of the claim to a filetime. Claim value: '{0}'.", claim.Value);
			flag = false;
		}
		else
		{
			try
			{
				dateTimeUtc = DateTime.FromFileTimeUtc(result);
				flag = true;
				ULS.SendTraceTag(6113475u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "TryGetValueAsFileTimeUtc: Successfully parsed time from claim value. Time: '{0}' Kind: '{1}'.", dateTimeUtc.Value.ToString(), dateTimeUtc.Value.Kind.ToString());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6113476u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "TryGetValueAsFileTimeUtc: Failed to parse filetime to a valid DateTime. Claim value: '{0}' FileTime: '{1}' Exception: '{2}'.", claim.Value, result.ToString(CultureInfo.InvariantCulture), ex.ToString());
				dateTimeUtc = null;
				flag = false;
			}
		}
		return flag;
	}
}
