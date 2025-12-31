using Microsoft.IdentityModel.Protocols.WSTrust;

namespace Microsoft.SharePoint;

internal sealed class SPRequestSecurityToken : RequestSecurityToken
{
	private SPRequestSecurityTokenProperties m_Properties;

	public new SPRequestSecurityTokenProperties Properties
	{
		get
		{
			if (m_Properties == null)
			{
				m_Properties = new SPRequestSecurityTokenProperties(base.Properties);
			}
			return m_Properties;
		}
	}

	public SPRequestSecurityToken()
	{
	}

	public SPRequestSecurityToken(string requestType)
		: base(requestType)
	{
	}
}
