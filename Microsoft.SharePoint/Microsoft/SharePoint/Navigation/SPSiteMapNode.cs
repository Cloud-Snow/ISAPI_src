using System.Web;

namespace Microsoft.SharePoint.Navigation;

internal class SPSiteMapNode : SiteMapNode
{
	private int m_iNumChildren;

	private int m_iId;

	private int m_iParentId;

	private SPSiteMapNodeType m_type;

	private string m_strRootFolder;

	private bool m_isDocLib;

	public int NumberOfChildren
	{
		get
		{
			return m_iNumChildren;
		}
		private set
		{
			m_iNumChildren = value;
		}
	}

	public int Id
	{
		get
		{
			return m_iId;
		}
		private set
		{
			m_iId = value;
		}
	}

	public int ParentId
	{
		get
		{
			return m_iParentId;
		}
		private set
		{
			m_iParentId = value;
		}
	}

	internal SPSiteMapNodeType Type
	{
		get
		{
			return m_type;
		}
		private set
		{
			m_type = value;
		}
	}

	internal string RootFolder
	{
		get
		{
			return m_strRootFolder;
		}
		set
		{
			m_strRootFolder = value;
		}
	}

	internal bool IsDocLib
	{
		get
		{
			return m_isDocLib;
		}
		set
		{
			m_isDocLib = value;
		}
	}

	internal SPSiteMapNode(SiteMapProvider provider, string key, string url, string title, int numberOfChildren, int id, int parentId, bool isDocLib, SPSiteMapNodeType type)
		: base(provider, key, url, title, title)
	{
		NumberOfChildren = numberOfChildren;
		Id = id;
		ParentId = parentId;
		Type = type;
		IsDocLib = isDocLib;
	}

	internal SPSiteMapNode(SiteMapProvider provider, string key, string url, string title, int numberOfChildren, int id, int parentId, bool isDocLib)
		: this(provider, key, url, title, numberOfChildren, id, parentId, isDocLib, SPSiteMapNodeType.NavNode)
	{
	}

	internal SPSiteMapNode(SiteMapProvider provider, string key, string url, string title, string strRootFolder, SPSiteMapNodeType type)
		: this(provider, key, url, title, 0, 0, 0, isDocLib: false, type)
	{
		RootFolder = strRootFolder;
	}
}
