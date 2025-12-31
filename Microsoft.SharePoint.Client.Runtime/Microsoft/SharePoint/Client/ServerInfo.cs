using System;
using System.Web.Configuration;
using Microsoft.SharePoint.Client.Application;

namespace Microsoft.SharePoint.Client;

public sealed class ServerInfo
{
	private Uri m_url;

	private System.Web.Configuration.AuthenticationMode? m_authenticationMode;

	public System.Web.Configuration.AuthenticationMode AuthenticationMode
	{
		get
		{
			if (!m_authenticationMode.HasValue)
			{
				Authentication authentication = new Authentication(m_url);
				Microsoft.SharePoint.Client.Application.AuthenticationMode authenticationMode = authentication.Mode();
				System.Web.Configuration.AuthenticationMode value = System.Web.Configuration.AuthenticationMode.Windows;
				switch (authenticationMode)
				{
				case Microsoft.SharePoint.Client.Application.AuthenticationMode.Forms:
					value = System.Web.Configuration.AuthenticationMode.Forms;
					break;
				case Microsoft.SharePoint.Client.Application.AuthenticationMode.None:
					value = System.Web.Configuration.AuthenticationMode.None;
					break;
				case Microsoft.SharePoint.Client.Application.AuthenticationMode.Passport:
					value = System.Web.Configuration.AuthenticationMode.Passport;
					break;
				case Microsoft.SharePoint.Client.Application.AuthenticationMode.Windows:
					value = System.Web.Configuration.AuthenticationMode.Windows;
					break;
				}
				m_authenticationMode = value;
			}
			return m_authenticationMode.Value;
		}
	}

	public ServerInfo(Uri url)
	{
		m_url = url;
	}
}
