using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a change to a user.</summary>
[ClientCallableType(Name = "ChangeUser", ServerTypeId = "{9bcb7adb-5a47-426e-886f-3ce841554cd9}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeUser : SPChange
{
	[Flags]
	private enum SPChangeUserFlags
	{
		None = 0,
		SiteAdminChange = 1,
		RequiresSiteLevelSecurityUpdate = 2
	}

	/// <summary>Gets the integer that identifies the user that changed.</summary>
	/// <returns>A 32-bit integer that identifies the user.</returns>
	[ClientCallable(Name = "UserId")]
	public int Id => (int)m_row[8];

	/// <summary>Gets a Boolean value that indicates whether a user has changed from an inactive state to an active state.</summary>
	/// <returns>true if the user's state has changed from inactive to active; otherwise, false.</returns>
	[ClientCallable]
	public bool Activate
	{
		get
		{
			if (m_row[5] is int num && num == Id)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Indicates whether the change adds or removes site administrator privileges.</summary>
	/// <returns>true if the change adds or removes site administrator privileges; otherwise, false.</returns>
	public bool IsSiteAdminChange
	{
		get
		{
			if (m_row[14] is int num && (num & 1) != 0)
			{
				return true;
			}
			return false;
		}
	}

	internal bool RequiresSiteLevelSecurityUpdate
	{
		get
		{
			if (base.ChangeType != SPChangeType.Delete)
			{
				throw new NotSupportedException();
			}
			if (m_row[14] is int num && (num & 2) == 0)
			{
				return false;
			}
			return true;
		}
	}

	internal SPChangeUser(SPChangeCollection changes, ArrayList rows, int rowIndex)
		: base(changes, rows, rowIndex)
	{
	}
}
