using System;
using System.IdentityModel.Selectors;
using System.IdentityModel.Tokens;
using System.ServiceModel.Description;
using Microsoft.IdentityModel.Protocols.WSTrust;

namespace Microsoft.SharePoint;

internal sealed class SPRsaFederatedClientCredentials : FederatedClientCredentials
{
	private RsaSecurityToken m_RsaSecurityToken;

	public RsaSecurityToken RsaSecurityToken => m_RsaSecurityToken;

	public SPRsaFederatedClientCredentials(RsaSecurityToken rsaSecurityToken)
	{
		if (rsaSecurityToken == null)
		{
			throw new ArgumentNullException("rsaSecurityToken");
		}
		m_RsaSecurityToken = rsaSecurityToken;
	}

	public SPRsaFederatedClientCredentials(ClientCredentials other)
		: base(other)
	{
		if (!(other is SPRsaFederatedClientCredentials sPRsaFederatedClientCredentials))
		{
			throw new ArgumentOutOfRangeException("other");
		}
		m_RsaSecurityToken = sPRsaFederatedClientCredentials.RsaSecurityToken;
	}

	public override SecurityTokenManager CreateSecurityTokenManager()
	{
		return new SPRsaFederatedClientCredentialsSecurityTokenManager(this);
	}

	protected override ClientCredentials CloneCore()
	{
		return new SPRsaFederatedClientCredentials(this);
	}
}
