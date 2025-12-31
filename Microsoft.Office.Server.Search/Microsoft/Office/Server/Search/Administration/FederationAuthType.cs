using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the supported authentication protocols for connecting to federated search locations. </summary>
[DataContract]
public enum FederationAuthType
{
	/// <summary>No credentials are used to connect to the federated location.</summary>
	[EnumMember]
	Anonymous = 0,
	/// <summary />
	[EnumMember]
	LocalNTAuth = 1,
	/// <summary>The Basic authentication credentials configured for the location are used to connect to the federated location.  The same set of credentials are used for each connection to the federated location.</summary>
	[EnumMember]
	SingleAccountBasicAuth = 2,
	/// <summary>The forms authentication credentials configured for the location are used to connect to the federated location.  The same set of credentials are used for each connection to the federated location.</summary>
	[EnumMember]
	SingleAccountFormsAuthentication = 3,
	/// <summary>The cookie-based authentication credentials configured for the location are used to connect to the federated location.  The same set of credentials are used for each connection to the federated location.</summary>
	[EnumMember]
	SingleAccountCookie = 4,
	/// <summary>The Windows credentials specified for the Shared Service Provider’s application pool are used to connect to the federated location.</summary>
	[EnumMember]
	ApplicationPoolIdentity = 5,
	/// <summary>Kerberos credentials are used to connect to the federated location. </summary>
	[EnumMember]
	Kerberos = 7,
	/// <summary>The forms authentication credentials of the user who submitted the search query are used to connect to the federated location.</summary>
	[EnumMember]
	PerUserFormsAuthentication = 8,
	/// <summary>The cookie-based authentication credentials of the user who submitted the search query are used to connect to the federated location.</summary>
	[EnumMember]
	PerUserCookie = 9,
	/// <summary>The Single Sign-On (SSO) authentication credentials configured for the location are used to connect to the federated location.  The same set of credentials are used for each connection to the federated location.</summary>
	[EnumMember]
	SSO = 10,
	/// <summary>The Windows credentials configured for the location are used to connect to the federated location.  The same set of credentials are used for each connection to the federated location.</summary>
	[EnumMember]
	SingleAccountNTLM = 11,
	/// <summary>The Windows credentials of the user who submitted the search query are used to connect to the federated location.</summary>
	[EnumMember]
	PerUserNTLM = 12,
	/// <summary>The Digest authentication credentials configured for the location are used to connect to the federated location.  The same set of credentials are used for each connection to the federated location.</summary>
	[EnumMember]
	SingleAccountDigest = 13,
	/// <summary>The Digest authentication credentials of the user who submitted the search query are used to connect to the federated location.</summary>
	[EnumMember]
	PerUserDigest = 14,
	/// <summary>The Basic authentication credentials of the user who submitted the search query are used to connect to the federated location.</summary>
	[EnumMember]
	PerUserBasicAuth = 15,
	/// <summary>Reserved for future use.</summary>
	[EnumMember]
	Custom = 16,
	/// <summary>Reserved for future use.</summary>
	[EnumMember]
	PerUserCustom = 17
}
