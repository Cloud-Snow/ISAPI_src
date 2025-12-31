using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents user information from a user's user profile, such as e-mail address and name.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserInfo
{
	private Guid m_UserID;

	private string m_NTName;

	private string m_PreferredName;

	private string m_Email;

	/// <summary>Gets the globally unique identifier (GUID) for the current user.</summary>
	/// <returns>System.Guid object that represents the GUID for the current user.</returns>
	public Guid UserID => m_UserID;

	/// <summary>Gets the Microsoft Windows account name for the current user.</summary>
	/// <returns>String that represents the account name for the user.</returns>
	public string NTName => m_NTName;

	/// <summary>Gets the e-mail address of the current user.</summary>
	/// <returns>String. E-mail address of the current user.</returns>
	public string Email => m_Email;

	/// <summary>Gets the preferred name for the current user.</summary>
	/// <returns>String that represents the preferred name for the user</returns>
	public string PreferredName => m_PreferredName;

	internal UserInfo(Guid UserID, string NTName, string PreferredName, string Email)
	{
		m_UserID = UserID;
		m_NTName = NTName;
		m_PreferredName = PreferredName;
		m_Email = Email;
	}
}
