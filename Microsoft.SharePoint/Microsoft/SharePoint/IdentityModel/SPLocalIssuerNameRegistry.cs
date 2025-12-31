using System;
using System.IdentityModel.Tokens;
using Microsoft.IdentityModel.Tokens;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.SharePoint.IdentityModel;

internal class SPLocalIssuerNameRegistry : Microsoft.IdentityModel.Tokens.IssuerNameRegistry
{
	internal SPLocalIssuerNameRegistry()
	{
	}

	public override string GetIssuerName(SecurityToken securityToken)
	{
		string text = null;
		return GetIssuerName(securityToken, null);
	}

	public override string GetIssuerName(SecurityToken securityToken, string requestedIssuerName)
	{
		if (!(securityToken is X509SecurityToken x509SecurityToken))
		{
			throw new ArgumentException(null, "securityToken");
		}
		IAccessProvider localLoginProviderOrThrow = SPSecurityTokenServiceManager.Local.LocalLoginProviderOrThrow;
		if (!localLoginProviderOrThrow.SigningCertificate.Equals(x509SecurityToken.Certificate))
		{
			throw new SecurityTokenException(SPResource.GetString("IssuerIsNotTrusted"));
		}
		return localLoginProviderOrThrow.Name;
	}
}
