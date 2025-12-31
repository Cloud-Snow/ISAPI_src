using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides information about the single sign-on (SSO) provider for the credentials used to connect to the federated location.</summary>
[DataContract]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SsoAuthData : AuthenticationData
{
	[DataMember]
	private IDictionary<string, string> _nameValuePairs;

	[DataMember]
	private string _SsoAppId;

	/// <returns>A string representing the authentication scheme name.</returns>
	public string AuthScheme
	{
		get
		{
			try
			{
				if (_nameValuePairs != null)
				{
					return _nameValuePairs["AuthScheme"];
				}
				return null;
			}
			catch (KeyNotFoundException)
			{
			}
			return null;
		}
		set
		{
			if (_nameValuePairs == null)
			{
				_nameValuePairs = new Dictionary<string, string>();
			}
			_nameValuePairs["AuthScheme"] = value;
		}
	}

	/// <summary>Gets or sets a string representing the single sign-on (SSO) application.</summary>
	/// <returns>A string representing the SSO application name.</returns>
	public string SsoAppId
	{
		get
		{
			return _SsoAppId;
		}
		set
		{
			_SsoAppId = value;
		}
	}

	/// <summary>Initializes a new instance of the 
	/// <see cref="T:Microsoft.Office.Server.Search.Administration.SsoAuthData" /> class.</summary>
	public SsoAuthData()
	{
	}

	internal SsoAuthData(SearchServiceApplication searchApp, IDictionary<string, string> nameValuePairs, string otherData, Microsoft.Office.Server.Search.Administration.EncryptionType encryptionType)
	{
		base.SearchApplication = searchApp;
		_nameValuePairs = nameValuePairs;
		_SsoAppId = otherData;
	}

	internal override IDictionary<string, string> GetNameValueData(Microsoft.Office.Server.Search.Administration.EncryptionType encryptionType)
	{
		return _nameValuePairs;
	}

	internal override string GetOtherData()
	{
		return _SsoAppId;
	}
}
