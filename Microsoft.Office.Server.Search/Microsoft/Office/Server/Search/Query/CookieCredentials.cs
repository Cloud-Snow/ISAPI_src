using System;
using System.Net;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents an object that contains the credentials used to connect to federated search locations that are configured to use cookie-based authentication.</summary>
public class CookieCredentials : NetworkCredential
{
	private CookieCollection _cookies;

	private Uri _errorPage;

	/// <summary>Gets or sets the collection of authentication cookies.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Net.CookieCollection" />.</returns>
	public CookieCollection Cookies
	{
		get
		{
			return _cookies;
		}
		set
		{
			_cookies = value;
		}
	}

	/// <summary>Gets or sets the URL for the error page.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Uri" />
	/// .</returns>
	public Uri ErrorPage
	{
		get
		{
			return _errorPage;
		}
		set
		{
			_errorPage = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.CookieCredentials" /> class.</summary>
	protected CookieCredentials()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.CookieCredentials" /> class that contains the specified authentication cookie.</summary>
	/// <param name="cookie">A <see cref="T:System.Net.Cookie" /> containing the authentication cookie.</param>
	public CookieCredentials(Cookie cookie)
	{
		_cookies = new CookieCollection();
		_cookies.Add(cookie);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.CookieCredentials" /> class with the specified authentication cookies.</summary>
	/// <param name="cookies">A <see cref="T:System.Net. CookieCollection" /> containing the authentication cookies.</param>
	public CookieCredentials(CookieCollection cookies)
	{
		_cookies = cookies;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.CookieCredentials" /> class that contains the specified authentication cookies and cookie-based logon error page URL.</summary>
	/// <param name="cookie_c">A <see cref="T:System.Net. CookieCollection" /> containing the collection of the authentication cookie collections.</param>
	/// <param name="uri">The URI for the authentication cookies.</param>
	public CookieCredentials(CookieContainer cookie_c, Uri uri)
	{
		_cookies = cookie_c.GetCookies(uri);
	}
}
