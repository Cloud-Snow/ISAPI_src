namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Displays members of a WebPartZone in a document workspace home page. Membership is displayed as a  list, by using the <see cref="T:Microsoft.SharePoint.SPList" /> class.</summary>
public enum MembersWebPartDisplayType
{
	/// <summary>Indicates that the member of a WebPartZone is in the collection of user objects that are explicitly assigned permissions to access the Web site.</summary>
	WebUserGroups,
	/// <summary>Indicates whether this site is in a special group, based on <see cref="P:Microsoft.SharePoint.SPWeb.AllProperties" /> metadata of the site.</summary>
	WebMemberGroup,
	/// <summary>Indicates that the member of a WebPartZone is in a collection of group objects.  This collection is associated with a collection of user objects that are displayed on the Web site.</summary>
	GroupMembership
}
