using System;
using System.IdentityModel.Selectors;
using System.IdentityModel.Tokens;
using System.Security.Permissions;
using Microsoft.IdentityModel.Protocols.WSTrust;

namespace Microsoft.SharePoint;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class SPRsaFederatedClientCredentialsSecurityTokenManager : FederatedClientCredentialsSecurityTokenManager
{
	public SPRsaFederatedClientCredentialsSecurityTokenManager(FederatedClientCredentials federatedClientCredentials)
		: base(federatedClientCredentials)
	{
	}

	public override SecurityTokenProvider CreateSecurityTokenProvider(SecurityTokenRequirement tokenRequirement)
	{
		if (!(base.ClientCredentials is SPRsaFederatedClientCredentials sPRsaFederatedClientCredentials))
		{
			throw new InvalidOperationException("Invalid client credentials");
		}
		if (tokenRequirement.TokenType == "http://schemas.microsoft.com/ws/2006/05/identitymodel/tokens/Rsa" && tokenRequirement.KeyType == SecurityKeyType.AsymmetricKey && sPRsaFederatedClientCredentials != null && sPRsaFederatedClientCredentials.RsaSecurityToken != null)
		{
			return new SPRsaSecurityTokenProvider(sPRsaFederatedClientCredentials.RsaSecurityToken);
		}
		return base.CreateSecurityTokenProvider(tokenRequirement);
	}
}
