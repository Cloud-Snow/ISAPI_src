using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to a single value for a property.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileSingleValueChange : UserProfilePropertyValueChange
{
	private object m_oldValue;

	private bool m_bOldValueLoaded;

	/// <summary>Gets the value of the property before the change.</summary>
	/// <returns>The value of the property before the change.</returns>
	public object OldValue
	{
		get
		{
			if (!m_bOldValueLoaded)
			{
				LoadOldValue();
			}
			return m_oldValue;
		}
	}

	/// <summary>Gets the new value for the property that has been changed.</summary>
	/// <returns>The new value of the property after the change.</returns>
	public object NewValue => GetNewValue();

	private void LoadOldValue()
	{
		m_oldValue = null;
		m_bOldValueLoaded = true;
	}

	internal UserProfileSingleValueChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		base.NewValueInternal = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeObject(reader["NewValueData"]);
	}
}
