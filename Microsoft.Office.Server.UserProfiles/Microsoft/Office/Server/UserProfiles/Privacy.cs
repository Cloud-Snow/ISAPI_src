namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the privacy level that you can set on user profile data.</summary>
public enum Privacy
{
	/// <summary>Privacy level gives visibility of users' profile properties, and other My Site content, to everyone.</summary>
	Public = 1,
	/// <summary>Privacy level limits the visibility of users' profile properties, and other My Site content, to my colleagues.</summary>
	Contacts = 2,
	/// <summary>Privacy level limits the visibility of users' profile properties, and other My Site content, to my workgroup.</summary>
	Organization = 4,
	/// <summary>Privacy level limits the visibility of users' profile properties, and other My Site content, to my manager and me.</summary>
	Manager = 8,
	/// <summary>Privacy level limits the visibility of users' profile properties, and other My Site content, to me only.</summary>
	Private = 0x10,
	/// <summary>Privacy level is not set.</summary>
	NotSet = 0x40000000
}
