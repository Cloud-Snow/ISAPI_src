using System.IdentityModel.Tokens;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.ApplicationServices;

namespace Microsoft.SharePoint.IdentityModel;

internal interface IIdentityContext
{
	SecurityToken SecurityToken { get; }

	ClaimsIdentityCollection Identity { get; }

	SPIncomingOAuthIdentityType IdentityType { get; }

	bool IsTrustedForDelegation { get; }

	SPIncomingTokenType TokenType { get; }
}
