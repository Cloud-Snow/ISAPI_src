namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies the process identity type used by a Web application.</summary>
public enum IdentityType
{
	/// <summary>The application pool runs as NT AUTHORITY\SYSTEM. Value = 0.</summary>
	LocalSystem,
	/// <summary>The application pool runs as NT AUTHORITY\LOCAL SERVICE. Value = 1.</summary>
	LocalService,
	/// <summary>The application pool runs as NT AUTHORITY\NETWORK SERVICE. Value = 2.</summary>
	NetworkService,
	/// <summary>The application pool runs as a specific user account as defined by the WAMUserName metabase property. Value = 3.</summary>
	SpecificUser
}
