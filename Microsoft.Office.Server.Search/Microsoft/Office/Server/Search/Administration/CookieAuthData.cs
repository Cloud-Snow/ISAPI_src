using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents an object that contains authentication data used to connect to federated search locations that are configured to use cookie-based authentication. </summary>
[DataContract]
[KnownType(typeof(Cookie))]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CookieAuthData : AuthenticationData
{
	[DataMember]
	private CookieCollection _Cookies;

	[DataMember]
	private string _ErrorPageUrl;

	/// <summary>Gets or sets the collection of authentication cookies.</summary>
	/// <returns>A System.Net.CookieCollection containing authentication cookies.</returns>
	public CookieCollection Cookies
	{
		get
		{
			return _Cookies;
		}
		set
		{
			_Cookies = value;
		}
	}

	/// <summary>Gets or sets the error page URL for the cookie-based authentication logon</summary>
	/// <returns>A string representing the URL for the logon error page.</returns>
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.CookieAuthData" /> class.</summary>
	public CookieAuthData()
	{
		_Cookies = new CookieCollection();
	}

	internal CookieAuthData(SearchServiceApplication searchApp, IDictionary<string, string> nameValuePairs, string otherData, Microsoft.Office.Server.Search.Administration.EncryptionType encryptionType)
		: this()
	{
		base.SearchApplication = searchApp;
		if (nameValuePairs == null)
		{
			ULS.SendTraceTag(1684825652u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "No cookies were found. nameValuePairs is null");
			return;
		}
		foreach (string value in nameValuePairs.Values)
		{
			if (string.IsNullOrEmpty(value))
			{
				continue;
			}
			try
			{
				byte[] buffer = Convert.FromBase64String(value);
				using MemoryStream serializationStream = new MemoryStream(buffer);
				BinaryFormatter binaryFormatter = new BinaryFormatter();
				if (binaryFormatter.Deserialize(serializationStream) is Cookie cookie)
				{
					_Cookies.Add(cookie);
				}
			}
			catch (SerializationException ex)
			{
				ULS.SendTraceTag(1684825653u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Error while deserializing the cookies: {0}", ex.ToString());
			}
		}
		if (_Cookies.Count <= 0)
		{
			ULS.SendTraceTag(1684825654u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "No cookies were found.");
		}
		_ErrorPageUrl = otherData;
	}

	internal override IDictionary<string, string> GetNameValueData(Microsoft.Office.Server.Search.Administration.EncryptionType encryptionType)
	{
		IDictionary<string, string> dictionary = new Dictionary<string, string>();
		foreach (Cookie cookie in _Cookies)
		{
			string name = cookie.Name;
			if (dictionary.ContainsKey(name))
			{
				ULS.SendTraceTag(1684825655u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Duplicate cookie name. Skipping this cookie: {0}", name);
				continue;
			}
			try
			{
				using MemoryStream memoryStream = new MemoryStream();
				BinaryFormatter binaryFormatter = new BinaryFormatter();
				binaryFormatter.Serialize(memoryStream, cookie);
				string value = Convert.ToBase64String(memoryStream.ToArray());
				dictionary.Add(name, value);
			}
			catch (SerializationException ex)
			{
				ULS.SendTraceTag(1684825656u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Error while serializing the cookies: {0}", ex.ToString());
				throw;
			}
		}
		if (dictionary == null || dictionary.Count <= 0)
		{
			return null;
		}
		return dictionary;
	}

	internal override string GetOtherData()
	{
		return ErrorPageUrl;
	}
}
