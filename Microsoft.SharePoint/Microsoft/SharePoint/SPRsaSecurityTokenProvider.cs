using System;
using System.IdentityModel.Selectors;
using System.IdentityModel.Tokens;

namespace Microsoft.SharePoint;

internal sealed class SPRsaSecurityTokenProvider : SecurityTokenProvider
{
	private RsaSecurityToken m_Token;

	internal SPRsaSecurityTokenProvider(RsaSecurityToken token)
	{
		if (token == null)
		{
			throw new ArgumentNullException("token");
		}
		m_Token = token;
	}

	protected override SecurityToken GetTokenCore(TimeSpan timeout)
	{
		return m_Token;
	}
}
