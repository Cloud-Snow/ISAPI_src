using System.Collections;
using System.Threading;
using System.Web.UI;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileTreeNodeBase : IHierarchyData
{
	protected Microsoft.Office.Server.UserProfiles.ProfileTreeBase m_profileTree;

	protected int m_IsFullyCached;

	protected long m_recordId;

	protected long m_parentRecordId;

	private ArrayList m_children;

	protected string m_displayName;

	private string m_profileId;

	public bool HasChildren
	{
		get
		{
			if (Children != null && Children.Count > 0)
			{
				return true;
			}
			return false;
		}
	}

	public string Type => "Cached Profile Tree Node";

	public object Item => this;

	public string Path => null;

	public long ParentRecordId => m_parentRecordId;

	public virtual string DisplayName => m_displayName;

	public ArrayList Children
	{
		get
		{
			if (!IsFullyCached)
			{
				ProfileTree.Add(RecordId);
			}
			return m_children;
		}
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTreeBase ProfileTree => m_profileTree;

	public long RecordId => m_recordId;

	public virtual string ProfileId
	{
		get
		{
			return m_profileId;
		}
		set
		{
			m_profileId = value;
		}
	}

	public bool IsFullyCached => m_IsFullyCached == 1;

	public string PictureUrl => null;

	public ProfileTreeNodeBase(Microsoft.Office.Server.UserProfiles.ProfileTree profileTree, Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase node)
	{
		m_profileTree = profileTree;
		m_recordId = node.RecordId;
		m_parentRecordId = node.ParentRecordId;
		m_displayName = node.DisplayName;
	}

	public ProfileTreeNodeBase(Microsoft.Office.Server.UserProfiles.ProfileTreeCache profileTree, long recordId, long parentRecordId, string displayName)
	{
		m_profileTree = profileTree;
		m_recordId = recordId;
		m_parentRecordId = parentRecordId;
		m_displayName = displayName;
	}

	public ProfileTreeNodeBase(Microsoft.Office.Server.UserProfiles.ProfileTreeCache profileTree)
	{
		m_profileTree = profileTree;
	}

	public override string ToString()
	{
		return DisplayName;
	}

	public virtual IHierarchyData GetParent()
	{
		if (ParentRecordId == -1)
		{
			return null;
		}
		return ProfileTree.GetNodeFromTree(ParentRecordId);
	}

	public IHierarchicalEnumerable GetChildren()
	{
		ArrayList children = Children;
		if (children != null && children.Count > 0)
		{
			return new Microsoft.Office.Server.UserProfiles.ProfileHierarchicalEnumerable(children);
		}
		return null;
	}

	public void SetIsFullyCached(out bool wasAlreadyFullyCached)
	{
		wasAlreadyFullyCached = Interlocked.Exchange(ref m_IsFullyCached, 1) == 1;
	}

	public void AddChild(Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase node)
	{
		if (m_children == null)
		{
			m_children = new ArrayList();
		}
		if (!m_children.Contains(node))
		{
			m_children.Add(node);
		}
	}

	public bool Update(ProfileBase profile)
	{
		bool result = false;
		if (m_displayName != profile.DisplayName)
		{
			m_displayName = profile.DisplayName;
			result = true;
		}
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)GetParent();
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase2 = null;
		if (profile.Parent != null)
		{
			profileTreeNodeBase2 = ((profile.Parent.ProfileType != profile.ProfileType) ? Microsoft.Office.Server.UserProfiles.ProfileMasterCache.GetProfileMasterCache().UserTree[profile.Parent.RecordId] : ProfileTree[profile.Parent.RecordId]);
		}
		if (profileTreeNodeBase != profileTreeNodeBase2)
		{
			m_parentRecordId = profileTreeNodeBase2.ParentRecordId;
			if (this is Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization profileTreeNodeOrganization)
			{
				profileTreeNodeOrganization.ParentType = ((profile.Parent != null) ? profile.Parent.ProfileType : ProfileType.Organization);
			}
			profileTreeNodeBase?.Children.Remove(this);
			if (GetType() == profileTreeNodeBase2.GetType())
			{
				profileTreeNodeBase2.Children.Add(this);
			}
			result = true;
		}
		return result;
	}

	public virtual Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase Clone(Microsoft.Office.Server.UserProfiles.ProfileTree profileTree)
	{
		return new Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase(profileTree, this);
	}
}
