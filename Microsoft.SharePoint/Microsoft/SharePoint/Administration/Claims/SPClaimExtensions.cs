using Microsoft.IdentityModel.Claims;

namespace Microsoft.SharePoint.Administration.Claims;

internal static class SPClaimExtensions
{
	internal static Claim CreateClaim(this SPClaim self)
	{
		return new Claim(self.ClaimType, self.Value, self.ValueType, null, self.OriginalIssuer);
	}
}
