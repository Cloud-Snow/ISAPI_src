namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the format for user profile account names. </summary>
public enum UserFormat
{
	/// <summary>A Windows NT 4.0 account name.</summary>
	NTAccountName = 1,
	/// <summary>A distinguished name.</summary>
	DistinguishedName = 2,
	/// <summary>The user principal name.</summary>
	UserPrincipalName = 3,
	/// <summary>The display name.</summary>
	DisplayName = 4,
	/// <summary>A globally unique identifier.</summary>
	GUID = 5,
	/// <summary>An unknown type.</summary>
	UNKNOWN = 100
}
