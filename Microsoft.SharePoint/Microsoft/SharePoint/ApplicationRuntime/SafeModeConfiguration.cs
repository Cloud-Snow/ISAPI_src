using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.ApplicationRuntime;

internal class SafeModeConfiguration
{
	internal PageParserPathDirectoryNode m_pageParserPathDirectoryRootNode;

	private bool m_allowPageLevelTrace;

	private int m_maxControls = 200;

	private int m_directFileDependencies = 10;

	private int m_totalFileDependencies = 50;

	private bool m_controlCompatMode;

	private bool m_callStack;

	internal PageParserPathDirectoryNode PageParserPathDirectoryRootNode => m_pageParserPathDirectoryRootNode;

	internal bool AllowPageLevelTrace
	{
		get
		{
			return m_allowPageLevelTrace;
		}
		set
		{
			m_allowPageLevelTrace = value;
		}
	}

	internal int MaxControls
	{
		get
		{
			return m_maxControls;
		}
		set
		{
			m_maxControls = value;
		}
	}

	internal int DirectFileDependencies
	{
		get
		{
			return m_directFileDependencies;
		}
		set
		{
			m_directFileDependencies = value;
		}
	}

	internal int TotalFileDependencies
	{
		get
		{
			return m_totalFileDependencies;
		}
		set
		{
			m_totalFileDependencies = value;
		}
	}

	internal bool ControlCompatMode
	{
		get
		{
			return m_controlCompatMode;
		}
		set
		{
			m_controlCompatMode = value;
		}
	}

	internal bool CallStack
	{
		get
		{
			return m_callStack;
		}
		set
		{
			m_callStack = value;
		}
	}

	internal SafeModeConfiguration()
	{
	}

	internal void AddPageParserPathNode(PageParserPathNode pageParserPathNode)
	{
		if (m_pageParserPathDirectoryRootNode == null)
		{
			m_pageParserPathDirectoryRootNode = PageParserPathDirectoryNode.CreateRootNode();
		}
		string text = DirectoryNode.ToAbsolute(pageParserPathNode.VirtualPath);
		if (!string.IsNullOrEmpty(text))
		{
			text = text.Trim();
		}
		if (!DirectoryNode.IsValidVirtualPath(text, out var isWildCardMatch))
		{
			throw new WebPartPageUserException(SPResource.GetString("SafModeBadAttributeVirtualPath", "PageParserPath", "VirtualPath", pageParserPathNode.VirtualPath));
		}
		if (pageParserPathNode.IncludeSubFoldersAttributeSet && !isWildCardMatch)
		{
			throw new WebPartPageUserException(SPResource.GetString("SafeModeBadAttributeVirtualPathIncludeSubFoldersCombo", "PageParserPath", "IncludeSubFolders", "VirtualPath"));
		}
		if (!m_pageParserPathDirectoryRootNode.AddVirtualPath(text, pageParserPathNode.IncludeSubFolders, new PageParserSettings(pageParserPathNode)))
		{
			throw new WebPartPageUserException(SPResource.GetString("SafeModeBadAttributeDuplicateVirtualPath", "PageParserPath", "VirtualPath", pageParserPathNode.VirtualPath));
		}
	}
}
