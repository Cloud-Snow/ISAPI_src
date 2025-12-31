using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a query for changes to an organization profile that are represented by <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfileChange" /> objects.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OrganizationProfileChangeQuery : ProfileBaseChangeQuery
{
	/// <summary>Gets or sets a Boolean value that determines whether changes to organization membership will be returned by the query.</summary>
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

	public OrganizationProfileChangeQuery()
		: this(AllChangeObjectTypes: true, AllChangeTypes: true)
	{
	}

	/// <param name="AllChangeObjectTypes"></param>
	/// <param name="AllChangeTypes"></param>
	public OrganizationProfileChangeQuery(bool AllChangeObjectTypes, bool AllChangeTypes)
		: base(AllChangeObjectTypes, AllChangeTypes)
	{
	}
}
