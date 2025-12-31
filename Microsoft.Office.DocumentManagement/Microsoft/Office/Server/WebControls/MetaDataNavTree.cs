using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

[MdsCompliant(IsCompliant = true)]
public class MetaDataNavTree : UserControl
{
	private class NavContentStyle : Style
	{
		protected override void FillStyleAttributes(CssStyleCollection attributes, IUrlResolutionService urlResolver)
		{
			base.FillStyleAttributes(attributes, urlResolver);
			if (attributes != null)
			{
				attributes[HtmlTextWriterStyle.MarginLeft] = DefaultNavWidth.ToString(CultureInfo.InvariantCulture);
			}
		}
	}

	protected KeyFiltersControl ListViewKeyFilters;

	protected SPHierarchyDataSourceControl TreeViewDataSource;

	protected SPTreeView WebTreeView;

	protected MetadataHierarchyDataSourceControl MetadataTreeViewDataSource;

	protected SPRememberScroll TreeViewRememberScroll;

	protected Panel TreeLabelPanel;

	private bool m_fCalledOnTreeViewLoad;

	private Unit m_defaultTreeViewHeight = 400;

	private Unit m_defaultTreeViewHeightForKeyFilters = 250;

	private static readonly Unit DefaultNavWidth = new Unit(230.0, UnitType.Pixel);

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.WebControls.SPHierarchyDataSourceControl" />
	/// .</returns>
	public SPHierarchyDataSourceControl BaseTreeViewDataSource
	{
		get
		{
			return TreeViewDataSource;
		}
		set
		{
			TreeViewDataSource = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.WebControls.SPTreeView" />
	/// .</returns>
	public SPTreeView BaseWebTreeView
	{
		get
		{
			return WebTreeView;
		}
		set
		{
			WebTreeView = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.WebControls.Unit" />
	/// .</returns>
	public Unit InitialTreeViewWidth
	{
		get
		{
			return TreeViewRememberScroll.Width;
		}
		set
		{
			TreeViewRememberScroll.Width = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.WebControls.Unit" />
	/// .</returns>
	public Unit InitialTreeViewHeight
	{
		get
		{
			return TreeViewRememberScroll.Height;
		}
		set
		{
			TreeViewRememberScroll.Height = value;
		}
	}

	private string LastSelectedNodePath
	{
		get
		{
			return ((string)ViewState["MDNT_SNP"]) ?? string.Empty;
		}
		set
		{
			ViewState["MDNT_SNP"] = value;
		}
	}

	internal bool SelectedNodeChanged { get; private set; }

	internal SPFolder SelectedFolderNode
	{
		get
		{
			if (!MetadataNavigationContext.Current.IsConfigPageFoldersOnly)
			{
				return null;
			}
			if (string.IsNullOrEmpty(MetadataNavigationContext.Current.UniqueNodePath))
			{
				return SPContext.Current.List.RootFolder;
			}
			Guid uniqueId = new Guid(MetadataNavigationContext.Current.UniqueNodePath);
			return SPContext.Current.List.GetItemByUniqueId(uniqueId).Folder;
		}
	}

	internal string UniqueNodeId => MetadataNavigationContext.Current.UniqueNodePath;

	internal Guid FieldId
	{
		get
		{
			if (MetadataNavigationContext.Current.SelectedHierarchy != null)
			{
				return MetadataNavigationContext.Current.SelectedHierarchy.FieldId;
			}
			return Guid.Empty;
		}
	}

	protected void CallOnTreeViewLoad()
	{
		if (!m_fCalledOnTreeViewLoad)
		{
			m_fCalledOnTreeViewLoad = true;
			WebTreeView.DataBound += TreeViewDataBound;
			MetadataNavigationContext.Current.OnTreeViewLoad(WebTreeView);
		}
	}

	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (MetadataNavigationContext.Current.HideTreeWhenKeyFiltersOnly)
		{
			TreeViewRememberScroll.Visible = false;
		}
		else
		{
			WebTreeView.PathSeparator = '\b';
			if (WebTreeView.DataBindings.Count > 0)
			{
				WebTreeView.DataBindings[0].ToolTipField = "ToolTip";
			}
		}
		ResizeGrippyForKeyFilters();
		CallOnTreeViewLoad();
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		MetadataNavigationContext.Current.EnsurePageInitEventHandling(this);
	}

	internal void PerLocationPageInit(bool fShowNonFolderNodes, MetadataNavigationContext.ConfigPageBreakawayUrlCallbackType breakawayNodeUrlCallback)
	{
		MetadataNavigationContext current = MetadataNavigationContext.Current;
		current.IsConfigPageMode = true;
		current.IsConfigPageFoldersOnly = !fShowNonFolderNodes;
		TreeLabelPanel.Visible = true;
		ListViewKeyFilters.Visible = false;
		current.CanUseMetaDataNavOnCurrentListView = true;
		if (!string.IsNullOrEmpty(base.Request.QueryString["ID"]))
		{
			SPFolder folder = (SPContext.Current.Item as SPListItem).Folder;
			current.SetNewContextLocation(SPContext.Current.Web, SPContext.Current.List, PerLocationViewManager.GetSpTreeViewUrlFromFolder(folder, SPContext.Current.List));
		}
		current.ConfigPageBreakawayUrlCallback = breakawayNodeUrlCallback;
	}

	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void TreeViewDataBound(object sender, EventArgs e)
	{
		if (Page.IsPostBack)
		{
			return;
		}
		MetadataNavigationContext current = MetadataNavigationContext.Current;
		if (!current.IsConfigPageMode)
		{
			if (WebTreeView.SelectedNode != null)
			{
				current.RegisterPlvScript();
			}
			return;
		}
		List<string> list = new List<string>();
		if (!current.IsConfigPageFoldersOnly)
		{
			MetadataNavigationSettings navigationSettings = current.NavigationSettings;
			if (navigationSettings != null)
			{
				foreach (MetadataNavigationHierarchy configuredHierarchy in navigationSettings.ConfiguredHierarchies)
				{
					foreach (NodeViewSettings configuredView in configuredHierarchy.ConfiguredViews)
					{
						if (configuredView.Count != 0)
						{
							list.Add(PerLocationViewManager.HumanReadablePath(current.List, configuredHierarchy.FieldId, configuredView.UniqueNodeId, '\b'.ToString()));
						}
					}
				}
			}
		}
		else
		{
			List<string> configPageBreakawayUrls = current.ConfigPageBreakawayUrls;
			foreach (string item in configPageBreakawayUrls)
			{
				SPFolder folder = current.Web.GetFolder(item);
				if (folder.Exists)
				{
					Guid uniqueId = folder.UniqueId;
					list.Add(PerLocationViewManager.HumanReadablePath(current.List, MetadataNavigationItem.SpecialFieldIdFolder, uniqueId.ToString(), '\b'.ToString()));
				}
			}
		}
		foreach (string item2 in list)
		{
			int num = -1;
			while ((num = item2.IndexOf('\b', num + 1)) > 0)
			{
				string valuePath = item2.Substring(0, num);
				TreeNode treeNode = WebTreeView.FindNode(valuePath);
				if (treeNode != null && treeNode.Expanded != true)
				{
					treeNode.Expand();
				}
			}
		}
	}

	protected override void OnUnload(EventArgs e)
	{
		MetadataNavigationContext.Current.ClearWebTreeCache();
		base.OnUnload(e);
	}

	internal void PerLocationPageLoad()
	{
		CallOnTreeViewLoad();
		SelectedNodeChanged = !string.Equals(WebTreeView.SelectedNodePath, LastSelectedNodePath, StringComparison.OrdinalIgnoreCase);
		if (SelectedNodeChanged)
		{
			LastSelectedNodePath = WebTreeView.SelectedNodePath;
		}
	}

	public void SetSelectedPath(string path)
	{
		WebTreeView.SelectedNodePath = path;
		if (SPUtility.ContextCompatibilityLevel >= 15)
		{
			ResizeGrippyForKeyFilters();
		}
	}

	internal void RefreshTree()
	{
		MetadataNavigationContext.Current.ConfigPageBreakawayUrls = null;
		WebTreeView.DataBind();
	}

	private void ResizeGrippyForKeyFilters()
	{
		if (MetadataNavigationContext.Current.ShowKeyFilters)
		{
			InitialTreeViewHeight = m_defaultTreeViewHeightForKeyFilters;
			Style style = new Style();
			style.Width = DefaultNavWidth;
			Style style2 = style;
			SPPageContentManager.RegisterInlineStyle(Page, style2, "BODY #s4-leftpanel, .res-nav-l");
			SPPageContentManager.RegisterInlineStyle(Page, new NavContentStyle(), "BODY #MSO_ContentTable");
		}
		else if (SPUtility.ContextCompatibilityLevel < 15)
		{
			InitialTreeViewHeight = m_defaultTreeViewHeight;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.MetaDataNavTree" /> object.</summary>
	public MetaDataNavTree()
	{
	}
}
