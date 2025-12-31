using System;
using System.Collections;
using System.Globalization;
using System.Web.UI;

namespace Microsoft.Office.Server.UserProfiles;

[Obsolete("This class is no longer supported.")]
internal class ProfileTreeNodeOrganization : Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase
{
	private ArrayList m_searchResult;

	private ProfileType m_parentType;

	public ArrayList SearchResult => m_searchResult;

	public ProfileType ParentType
	{
		get
		{
			return m_parentType;
		}
		set
		{
			m_parentType = value;
		}
	}

	public override string DisplayName
	{
		get
		{
			if (m_searchResult != null)
			{
				return m_displayName + " (" + m_searchResult.Count.ToString(NumberFormatInfo.CurrentInfo) + ")";
			}
			return m_displayName;
		}
	}

	public override string ProfileId => base.RecordId.ToString(CultureInfo.InvariantCulture);

	public ProfileTreeNodeOrganization(Microsoft.Office.Server.UserProfiles.ProfileTree profileTree, Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization node)
		: base(profileTree, node)
	{
		m_parentType = node.ParentType;
	}

	public ProfileTreeNodeOrganization(Microsoft.Office.Server.UserProfiles.ProfileTreeCache profileTree, long recordId, long parentRecordId, string displayName, ProfileType parentType)
		: base(profileTree)
	{
		m_recordId = recordId;
		m_parentType = parentType;
		if (recordId == -1)
		{
			m_parentRecordId = -1L;
			m_displayName = "Root Node";
		}
		else
		{
			m_parentRecordId = parentRecordId;
			m_displayName = displayName;
		}
	}

	public IEnumerable FindChildren()
	{
		return new Microsoft.Office.Server.UserProfiles.ProfileResultEnumerable(this);
	}

	public override IHierarchyData GetParent()
	{
		if (m_parentType == ProfileType.Organization)
		{
			return base.GetParent();
		}
		if (m_parentType == ProfileType.User)
		{
			return Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache().UserTree[m_parentRecordId];
		}
		return null;
	}

	public void AddSearchResult(Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase node)
	{
		if (m_searchResult == null)
		{
			m_searchResult = new ArrayList();
		}
		if (!m_searchResult.Contains(node))
		{
			m_searchResult.Add(node);
		}
	}

	public override Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase Clone(Microsoft.Office.Server.UserProfiles.ProfileTree profileTree)
	{
		return new Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization(profileTree, this);
	}
}
