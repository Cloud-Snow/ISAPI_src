using System;
using System.Collections.Generic;
using System.Net;
using Microsoft.SharePoint.Client.Application;

namespace Microsoft.SharePoint.Client;

public sealed class FormsAuthenticationLoginInfo
{
	private class CookieInfo
	{
		public CookieCollection Cookies;

		public DateTime Expires;
	}

	private string m_loginName;

	private string m_password;

	private bool m_cookieValid;

	private CookieContainer m_cookieContainer;

	private Dictionary<Uri, CookieInfo> m_authCookies;

	public string LoginName
	{
		get
		{
			return m_loginName;
		}
		set
		{
			if (m_loginName != value)
			{
				m_cookieValid = false;
			}
			m_loginName = value;
		}
	}

	public string Password
	{
		get
		{
			return m_password;
		}
		set
		{
			if (m_password != value)
			{
				m_cookieValid = false;
			}
			m_password = value;
		}
	}

	private CookieContainer CookieContainer
	{
		get
		{
			if (m_cookieContainer == null)
			{
				m_cookieContainer = new CookieContainer();
			}
			return m_cookieContainer;
		}
	}

	public Uri AuthenticationServiceUrl { get; set; }

	public FormsAuthenticationLoginInfo()
	{
	}

	public FormsAuthenticationLoginInfo(string loginName, string password)
	{
		m_loginName = loginName;
		m_password = password;
	}

	internal CookieCollection EnsureLogin(Uri contextUri)
	{
		if (m_authCookies == null || !m_cookieValid)
		{
			m_authCookies = new Dictionary<Uri, CookieInfo>();
			m_cookieValid = true;
		}
		contextUri = new Uri(contextUri, "/");
		CookieInfo value = null;
		if (m_authCookies.TryGetValue(contextUri, out value) && value.Expires > DateTime.UtcNow)
		{
			return value.Cookies;
		}
		value = Login(contextUri);
		m_authCookies[contextUri] = value;
		return value.Cookies;
	}

	private CookieInfo Login(Uri contextUri)
	{
		Uri uri = ((!(AuthenticationServiceUrl == null)) ? AuthenticationServiceUrl : new Uri(contextUri, "/_vti_bin/authentication.asmx"));
		Authentication authentication = new Authentication(uri);
		authentication.CookieContainer = CookieContainer;
		LoginResult loginResult = authentication.Login(LoginName, Password);
		CookieInfo cookieInfo = null;
		switch (loginResult.ErrorCode)
		{
		case LoginErrorCode.NotInFormsAuthenticationMode:
			throw new ServerException(Resources.GetString("ServerNotInFormsAuthenticationMode"), string.Empty, -1);
		case LoginErrorCode.PasswordNotMatch:
			throw new ServerException(Resources.GetString("FormsAuthenticationCannotLogin"), string.Empty, -1);
		case LoginErrorCode.NoError:
		{
			CookieCollection cookies = authentication.CookieContainer.GetCookies(new Uri(contextUri, "/"));
			cookieInfo = new CookieInfo();
			cookieInfo.Cookies = cookies;
			DateTime expires = DateTime.UtcNow.AddSeconds((double)loginResult.TimeoutSeconds * 0.75);
			cookieInfo.Expires = expires;
			break;
		}
		}
		if (cookieInfo == null)
		{
			throw new ServerException(Resources.GetString("FormsAuthenticationCannotLogin"), string.Empty, -1);
		}
		return cookieInfo;
	}
}
