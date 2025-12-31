namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines the type of the membership group.</summary>
public enum MembershipGroupType
{
	/// <summary>Membership group is a custom membership group.</summary>
	UserSpecified = 0,
	/// <summary>Membership group is a Distribution List (DL).</summary>
	DistributionList = 7,
	/// <summary>Membership group is a SharePoint site.</summary>
	SharePointSite = 8
}
