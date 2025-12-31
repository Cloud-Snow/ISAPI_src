using System;
using System.Collections.Generic;
using System.Net;
using System.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents an object that contains the credentials used to connect to federated search locations that are configured to use forms authentication.</summary>
public class FormsCredentials : CookieCredentials
{
	private Uri _formsPage;

	private Dictionary<string, string> _pairs;

	private Dictionary<string, SecureString> _securepairs;

	private string _method;

	/// <summary>Gets or sets the URL for the forms logon page.</summary>
	/// <returns>Returns the <see cref="T:System.Uri" /> for the forms logon page.</returns>
	public Uri FormsPage
	{
		get
		{
			return _formsPage;
		}
		set
		{
			_formsPage = value;
		}
	}

	/// <summary>Gets or sets the input values for the forms authentication logon page.</summary>
	/// <returns>A dictionary of string values that represent the logon input.</returns>
	public Dictionary<string, string> Pairs
	{
		get
		{
			return _pairs;
		}
		set
		{
			_pairs = value;
		}
	}

	/// <summary>Gets or sets the input values for the forms authentication logon page, stored as encrypted text.</summary>
	/// <returns>A dictionary of <see cref="T:System.Security.SecureString" /> values that represent the logon input.</returns>
	public Dictionary<string, SecureString> SecurePairs
	{
		get
		{
			return _securepairs;
		}
		set
		{
			_securepairs = value;
		}
	}

	/// <summary>Gets or sets the request method for the forms authentication logon page.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" /> representing the protocol method used for the request to the logon page.</returns>
	public string Method
	{
		get
		{
			return _method;
		}
		set
		{
			_method = value;
		}
	}

	private FormsCredentials()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FormsCredentials" /> class with the logon page URL and a dictionary object containing the input values passed in the logon request.</summary>
	/// <param name="formsPage">A string containing the logon page URL.</param>
	/// <param name="pairs">A name/value collection of inputs for the logon page.</param>
	public FormsCredentials(string formsPage, Dictionary<string, string> pairs)
	{
		_formsPage = new Uri(formsPage);
		_pairs = pairs;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FormsCredentials" /> class with the logon and error page URLs, and a dictionary object containing the logon page input, the request method, and the collection of authentication cookies for the forms authentication logon.</summary>
	/// <param name="formsPage">A string specifying the logon page URL.</param>
	/// <param name="errorPage">A string specifying the error page URL.</param>
	/// <param name="pairs">A collection of name/value pairs representing the logon page input.</param>
	/// <param name="method">A string specifying the protocol method used for the request to the logon page.</param>
	/// <param name="cookies">A <see cref="T:System.Net.CookieCollection" /> containing the forms authentication cookies.
	/// </param>
	public FormsCredentials(string formsPage, string errorPage, Dictionary<string, string> pairs, string method, CookieCollection cookies)
	{
		_formsPage = new Uri(formsPage);
		base.ErrorPage = new Uri(errorPage);
		_pairs = pairs;
		_securepairs = null;
		_method = method;
		base.Cookies = cookies;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FormsCredentials" /> class with the logon and error page URLs, a dictionary object containing logon input stored as string values, a dictionary object containing logon input stored as <see cref="T:System.Security.SecureStrings" /> values, the request method, and the collection of authentication cookies for the forms authentication logon.</summary>
	/// <param name="formsPage">A string specifying the logon page URL.</param>
	/// <param name="errorPage">A string specifying the error page URL.</param>
	/// <param name="pairs">A collection of name/value pairs representing the logon page input.
	/// </param>
	/// <param name="securepairs">A collection of name/value pairs stored as System.Security.SecureString values representing the logon page input.</param>
	/// <param name="method">A string specifying the protocol method used for the request to the logon page.</param>
	/// <param name="cookies">A <see cref="T:System.Net.CookieCollection" /> containing the forms authentication cookies.</param>
	public FormsCredentials(string formsPage, string errorPage, Dictionary<string, string> pairs, Dictionary<string, SecureString> securepairs, string method, CookieCollection cookies)
	{
		_formsPage = new Uri(formsPage);
		base.ErrorPage = new Uri(errorPage);
		_pairs = pairs;
		_securepairs = securepairs;
		_method = method;
		base.Cookies = cookies;
	}
}
