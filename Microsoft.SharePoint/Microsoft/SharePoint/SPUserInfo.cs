namespace Microsoft.SharePoint;

/// <summary>Defines information about a user who is not currently registered in the content database.</summary>
public struct SPUserInfo
{
	/// <summary>Contains the user name (DOMAIN\User_Alias) of the user.</summary>
	public string LoginName;

	/// <summary>Contains the display name of the user.</summary>
	public string Name;

	/// <summary>Contains the e-mail address of the user.</summary>
	public string Email;

	/// <summary>Contains notes for the user.</summary>
	public string Notes;
}
