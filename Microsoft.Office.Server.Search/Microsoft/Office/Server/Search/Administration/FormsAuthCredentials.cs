using System.Collections.Generic;
using System.Net;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents an object that contains the forms authentication credentials for connecting to federated search locations.</summary>
[DataContract]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class FormsAuthCredentials : SecurableAuthData
{
	private const string AuthMethodKey = "SEARCH_FEDERATION_FORMSAUTH_AUTHMETHOD";

	private const string ErrorPageUrlKey = "SEARCH_FEDERATION_FORMSAUTH_ERRORPAGEURL";

	private const string AuthSchemeKey = "SEARCH_FEDERATION_FORMSAUTH_AUTHSCHEMENAME";

	[DataMember]
	private string _AuthSubmissionPath;

	[DataMember]
	private string _AuthSubmissionMethod;

	[DataMember]
	private string _AuthSchemeName;

	[DataMember]
	private string _ErrorPageUrl;

	private CookieCollection _cookies;

	/// <summary>Gets or sets the protocol method for the request to the forms authentication logon page. </summary>
	/// <returns>A string specifying the protocol method used for the request to the logon page. </returns>
	public string AuthSubmissionMethod
	{
		get
		{
			return _AuthSubmissionMethod;
		}
		set
		{
			_AuthSubmissionMethod = value;
		}
	}

	/// <summary>Gets or sets the forms authentication logon page URL.</summary>
	/// <returns>A string representing the logon page URL. </returns>
	public string AuthSubmissionPath
	{
		get
		{
			return _AuthSubmissionPath;
		}
		set
		{
			_AuthSubmissionPath = value;
		}
	}

	/// <summary>Gets or sets the forms authentication logon error page URL.</summary>
	/// <returns>A string representing the logon error page URL.</returns>
	public string ErrorPageUrl
	{
		get
		{
			return _ErrorPageUrl;
		}
		set
		{
			_ErrorPageUrl = value;
		}
	}

	/// <returns>A string containing the authentication scheme name.</returns>
	public string AuthSchemeName
	{
		get
		{
			if (string.IsNullOrEmpty(_AuthSchemeName))
			{
				return "FormsAuth";
			}
			return _AuthSchemeName;
		}
		set
		{
			_AuthSchemeName = value;
		}
	}

	internal CookieCollection Cookies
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.FormsAuthCredentials" /> class.</summary>
	public FormsAuthCredentials()
	{
	}

	internal FormsAuthCredentials(SearchServiceApplication searchApp, IDictionary<string, string> nameValuePairs, string otherData, Microsoft.Office.Server.Search.Administration.EncryptionType encryptionType)
		: base(searchApp, nameValuePairs, otherData, encryptionType)
	{
		_AuthSubmissionPath = otherData;
		if (base.NameValuePairs.ContainsKey("SEARCH_FEDERATION_FORMSAUTH_AUTHMETHOD"))
		{
			_AuthSubmissionMethod = base.NameValuePairs["SEARCH_FEDERATION_FORMSAUTH_AUTHMETHOD"];
			base.NameValuePairs.Remove("SEARCH_FEDERATION_FORMSAUTH_AUTHMETHOD");
		}
		if (base.NameValuePairs.ContainsKey("SEARCH_FEDERATION_FORMSAUTH_ERRORPAGEURL"))
		{
			_ErrorPageUrl = base.NameValuePairs["SEARCH_FEDERATION_FORMSAUTH_ERRORPAGEURL"];
			base.NameValuePairs.Remove("SEARCH_FEDERATION_FORMSAUTH_ERRORPAGEURL");
		}
		if (base.NameValuePairs.ContainsKey("SEARCH_FEDERATION_FORMSAUTH_AUTHSCHEMENAME"))
		{
			_ErrorPageUrl = base.NameValuePairs["SEARCH_FEDERATION_FORMSAUTH_AUTHSCHEMENAME"];
			base.NameValuePairs.Remove("SEARCH_FEDERATION_FORMSAUTH_AUTHSCHEMENAME");
		}
	}

	internal override string GetOtherData()
	{
		return AuthSubmissionPath;
	}

	internal override IDictionary<string, string> GetNameValueData(Microsoft.Office.Server.Search.Administration.EncryptionType encryptionType)
	{
		IDictionary<string, string> nameValueData = base.GetNameValueData(encryptionType);
		if (!string.IsNullOrEmpty(_AuthSubmissionMethod))
		{
			nameValueData["SEARCH_FEDERATION_FORMSAUTH_AUTHMETHOD"] = _AuthSubmissionMethod;
		}
		if (!string.IsNullOrEmpty(_ErrorPageUrl))
		{
			nameValueData["SEARCH_FEDERATION_FORMSAUTH_ERRORPAGEURL"] = _ErrorPageUrl;
		}
		if (!string.IsNullOrEmpty(_AuthSchemeName))
		{
			nameValueData["SEARCH_FEDERATION_FORMSAUTH_AUTHSCHEMENAME"] = _AuthSchemeName;
		}
		return nameValueData;
	}
}
