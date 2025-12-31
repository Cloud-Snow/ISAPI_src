using System;
using System.Net;

namespace Microsoft.SharePoint.Client;

internal class SharePointOnlineAuthenticationModule : IAuthenticationModule
{
	private const string EmptyAuthorization = " ";

	private static object s_lock = new object();

	private static SharePointOnlineAuthenticationModule s_instance;

	public string AuthenticationType => "SPOIDCRL";

	public bool CanPreAuthenticate => true;

	private SharePointOnlineAuthenticationModule()
	{
	}

	public Authorization Authenticate(string challenge, WebRequest request, ICredentials credentials)
	{
		if (credentials is SharePointOnlineCredentials spoCredentials && GetSpoAuthCookieAndUpdateRequest(request, spoCredentials, preAuthentication: false))
		{
			return new Authorization(" ");
		}
		return null;
	}

	public Authorization PreAuthenticate(WebRequest request, ICredentials credentials)
	{
		if (credentials is SharePointOnlineCredentials spoCredentials)
		{
			GetSpoAuthCookieAndUpdateRequest(request, spoCredentials, preAuthentication: true);
		}
		return null;
	}

	private bool GetSpoAuthCookieAndUpdateRequest(WebRequest request, SharePointOnlineCredentials spoCredentials, bool preAuthentication)
	{
		string text = request.RequestUri.ToString();
		int num = text.IndexOf('?');
		if (num > 0)
		{
			text = text.Substring(0, num);
		}
		num = text.IndexOf('#');
		if (num > 0)
		{
			text = text.Substring(0, num);
		}
		num = text.IndexOf("/_vti_bin", StringComparison.OrdinalIgnoreCase);
		if (num > 0)
		{
			text = text.Substring(0, num);
		}
		num = text.IndexOf("/_api", StringComparison.OrdinalIgnoreCase);
		if (num > 0)
		{
			text = text.Substring(0, num);
		}
		Uri url = new Uri(text);
		string authenticationCookie;
		if (preAuthentication)
		{
			authenticationCookie = spoCredentials.GetAuthenticationCookie(url, refresh: false, alwaysThrowOnFailure: true);
			if (string.IsNullOrEmpty(authenticationCookie))
			{
				authenticationCookie = spoCredentials.GetAuthenticationCookie(url, refresh: true, alwaysThrowOnFailure: true);
			}
		}
		else
		{
			authenticationCookie = spoCredentials.GetAuthenticationCookie(url, refresh: true, alwaysThrowOnFailure: true);
		}
		if (!string.IsNullOrEmpty(authenticationCookie))
		{
			request.Headers[HttpRequestHeader.Cookie] = authenticationCookie;
			return true;
		}
		return false;
	}

	internal static void EnsureRegistered()
	{
		if (s_instance != null)
		{
			return;
		}
		lock (s_lock)
		{
			if (s_instance == null)
			{
				s_instance = new SharePointOnlineAuthenticationModule();
				AuthenticationManager.Register(s_instance);
			}
		}
	}
}
