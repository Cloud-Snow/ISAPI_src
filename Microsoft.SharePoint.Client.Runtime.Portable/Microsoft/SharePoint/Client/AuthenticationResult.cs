using System;
using System.Net;

namespace Microsoft.SharePoint.Client;

public sealed class AuthenticationResult
{
	private CookieContainer m_cookieContainer;

	public CookieContainer CookieContainer => m_cookieContainer;

	internal AuthenticationResult(CookieContainer cookieContainer)
	{
		if (cookieContainer == null)
		{
			throw new ArgumentNullException("cookieContainer");
		}
		m_cookieContainer = cookieContainer;
	}
}
