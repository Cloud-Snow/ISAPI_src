namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the type of quick link group.</summary>
public enum QuickLinkGroupType
{
	/// <summary>The quick link group is a custom type associated with a specific link.</summary>
	UserSpecified = 0,
	/// <summary>The quick link group type is a best bet associated with a specific link.</summary>
	BestBet = 1,
	/// <summary>The quick link group is a general type associated with a specific link.</summary>
	General = 2,
	/// <summary />
	DocumentLibrary = 3,
	/// <summary />
	AssetLibrary = 4,
	/// <summary />
	ProcessRepository = 6
}
