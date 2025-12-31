using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a query for changes in a user profile.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileChangeQuery : ProfileBaseChangeQuery
{
	public bool Anniversary
	{
		get
		{
			return (m_objectTypeMask & 4) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 4;
			}
			else
			{
				m_objectTypeMask &= -5;
			}
		}
	}

	public bool DistributionListMembership
	{
		get
		{
			return (m_objectTypeMask & 8) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 8;
			}
			else
			{
				m_objectTypeMask &= -9;
			}
		}
	}

	public bool SiteMembership
	{
		get
		{
			return (m_objectTypeMask & 0x10) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 16;
			}
			else
			{
				m_objectTypeMask &= -17;
			}
		}
	}

	public bool QuickLink
	{
		get
		{
			return (m_objectTypeMask & 0x20) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 32;
			}
			else
			{
				m_objectTypeMask &= -33;
			}
		}
	}

	public bool Colleague
	{
		get
		{
			return (m_objectTypeMask & 0x40) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 64;
			}
			else
			{
				m_objectTypeMask &= -65;
			}
		}
	}

	public bool WebLog
	{
		get
		{
			return (m_objectTypeMask & 0x200) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 512;
			}
			else
			{
				m_objectTypeMask &= -513;
			}
		}
	}

	public bool PersonalizationSite
	{
		get
		{
			return (m_objectTypeMask & 0x80) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 128;
			}
			else
			{
				m_objectTypeMask &= -129;
			}
		}
	}

	public bool UserProfile
	{
		get
		{
			return (m_objectTypeMask & 0x100) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 256;
			}
			else
			{
				m_objectTypeMask &= -257;
			}
		}
	}

	/// <summary>Gets or sets a value indicating whether to include organization membership changes.</summary>
	[Obsolete("This property is no longer supported.")]
	public bool OrganizationMembership
	{
		get
		{
			return (m_objectTypeMask & 0x1000) != 0;
		}
		set
		{
			if (value)
			{
				m_objectTypeMask |= 4096;
			}
			else
			{
				m_objectTypeMask &= -4097;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeQuery" /> class.</summary>
	public UserProfileChangeQuery()
		: this(AllChangeObjectTypes: true, AllChangeTypes: true)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeQuery" /> class.</summary>
	/// <param name="AllChangeObjectTypes"></param>
	/// <param name="AllChangeTypes"></param>
	public UserProfileChangeQuery(bool AllChangeObjectTypes, bool AllChangeTypes)
		: base(AllChangeObjectTypes, AllChangeTypes)
	{
	}
}
