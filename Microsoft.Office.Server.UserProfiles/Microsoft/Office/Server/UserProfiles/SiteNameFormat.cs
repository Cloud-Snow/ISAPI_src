namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the site naming convention used to create personal sites. </summary>
public enum SiteNameFormat
{
	/// <summary>An unknown format.</summary>
	UNKNOWN,
	/// <summary>You are using user name format and throw an exception if there is already an existing site.</summary>
	Username_CollisionError,
	/// <summary>You are using user name format (instead of domain user name format). Use domain user name format if there is already an existing site for the user name.</summary>
	Username_CollisionDomain,
	/// <summary>The domain user name format.</summary>
	Domain_Username
}
