using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents one query of the profile change logs.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProfileBaseChangeQuery
{
	internal int m_objectTypeMask;

	internal int m_changeTypeMask;

	private UserProfileChangeToken m_changeTokenStart;

	/// <summary>Gets or sets the a value that determines whether to include the SingleValueProperty field from <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes" /> in the query.</summary>
	public bool SingleValueProperty
	{
		get
		{
			return (m_objectTypeMask & 1) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 1;
			}
			else
			{
				m_objectTypeMask &= -2;
			}
		}
	}

	/// <summary>Gets or sets the a value that determines whether to include the MultiValueProperty field from <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes" /> in the query.</summary>
	public bool MultiValueProperty
	{
		get
		{
			return (m_objectTypeMask & 2) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 2;
			}
			else
			{
				m_objectTypeMask &= -3;
			}
		}
	}

	/// <summary>Gets or sets the a value that determines whether to include the Custom field from <see cref="T:Microsoft.Office.Server.UserProfiles.ObjectTypes" /> in the query.</summary>
	public bool Custom
	{
		get
		{
			return (m_objectTypeMask & 0x400) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 1024;
			}
			else
			{
				m_objectTypeMask &= -1025;
			}
		}
	}

	/// <summary>Gets or sets a value that determines whether to include the Add field from <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTypes" /> in the query.</summary>
	public bool Add
	{
		get
		{
			return (m_changeTypeMask & 1) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMask |= 1;
			}
			else
			{
				m_changeTypeMask &= -2;
			}
		}
	}

	/// <summary>Gets or sets a value that determines whether to include the Update field from <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTypes" /> in the query.</summary>
	public bool Update
	{
		get
		{
			return (m_changeTypeMask & 2) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMask |= 2;
			}
			else
			{
				m_changeTypeMask &= -3;
			}
		}
	}

	/// <summary>Gets or sets a value that determines whether to include the Metadata field from <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTypes" /> in the query.</summary>
	public bool UpdateMetadata
	{
		get
		{
			return (m_changeTypeMask & 8) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMask |= 8;
			}
			else
			{
				m_changeTypeMask &= -9;
			}
		}
	}

	/// <summary>Gets or sets a value that determines whether to include the Delete field from <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTypes" /> in the query.</summary>
	public bool Delete
	{
		get
		{
			return (m_changeTypeMask & 4) != 0;
		}
		set
		{
			if (value)
			{
				m_changeTypeMask |= 4;
			}
			else
			{
				m_changeTypeMask &= -5;
			}
		}
	}

	/// <summary>Gets or sets the starting location in the user profile change logs for this query.</summary>
	public UserProfileChangeToken ChangeTokenStart
	{
		get
		{
			return m_changeTokenStart;
		}
		set
		{
			m_changeTokenStart = value;
		}
	}

	internal ProfileBaseChangeQuery(bool AllChangeObjectTypes, bool AllChangeTypes)
	{
		if (AllChangeObjectTypes)
		{
			m_objectTypeMask = 8191;
		}
		else
		{
			m_objectTypeMask = 0;
		}
		if (AllChangeTypes)
		{
			m_changeTypeMask = 15;
		}
		else
		{
			m_changeTypeMask = 0;
		}
		m_changeTokenStart = new UserProfileChangeToken();
	}
}
