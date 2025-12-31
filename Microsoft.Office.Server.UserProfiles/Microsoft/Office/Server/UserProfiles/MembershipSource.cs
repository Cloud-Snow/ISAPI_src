namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the membership source.</summary>
public enum MembershipSource
{
	/// <summary>The source of the membership is a distribution list (DL).</summary>
	DistributionList,
	/// <summary>The source of the membership is a SharePoint site.</summary>
	SharePointSite,
	/// <summary>The source of the membership is a custom membership that a user created.</summary>
	Other
}
