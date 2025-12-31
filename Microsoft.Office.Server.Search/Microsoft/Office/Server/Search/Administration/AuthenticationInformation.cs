using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides access to the authentication information used to connect to a federated search location.</summary>
[DataContract]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class AuthenticationInformation
{
	private SearchServiceApplication _SearchApp;

	private FederationAuthType _AuthenticationType;

	private AuthenticationData _Data;

	internal SearchServiceApplication SearchApplication
	{
		get
		{
			return _SearchApp;
		}
		set
		{
			_SearchApp = value;
			if (_Data != null)
			{
				_Data.SearchApplication = value;
			}
		}
	}

	/// <summary>Gets or sets the authentication type and protocol used to connect to the federated location. </summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.FederationAuthType" /> enumeration.</returns>
	[DataMember]
	public FederationAuthType AuthenticationType
	{
		get
		{
			return _AuthenticationType;
		}
		set
		{
			_AuthenticationType = value;
		}
	}

	/// <summary>Gets or sets the authentication data used for connecting to the federated search location.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.Search.Administration.AuthenticationData" /> object.</returns>
	[DataMember]
	public AuthenticationData Data
	{
		get
		{
			return _Data;
		}
		set
		{
			_Data = value;
			if (_Data != null)
			{
				_Data.SearchApplication = SearchApplication;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.AuthenticationInformation" /> class.</summary>
	/// <param name="type"></param>
	public AuthenticationInformation(FederationAuthType type)
	{
		AuthenticationType = type;
	}

	internal string GetSerializedData()
	{
		if (Data != null)
		{
			return Data.SerializeForSQL();
		}
		return null;
	}
}
