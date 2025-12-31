using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>An ASP.NET hierarchical data source that is used with the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[ParseChildren(ChildrenAsProperties = true, DefaultProperty = "SwitchableProperties")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:PortalSiteMapDataSource runat=\"server\" />")]
public class PortalSiteMapDataSource : SiteMapDataSource
{
	private bool treatStartingNodeAsCurrent = true;

	private NodeTypes trimNonCurrentTypes;

	private NodeTypes trimNonAncestorTypes;

	private NodeTypes trimNonAncestorDescendantTypes;

	private bool enableInheritance = true;

	private PortalSiteMapNode trimmingNode;

	private SwitchableDataSourceBehavior switchableBehavior;

	/// <summary>Gets or sets a value that indicates whether or not to enact inheritance settings.</summary>
	[Category("Behavior")]
	public bool EnableInheritance
	{
		get
		{
			return enableInheritance;
		}
		set
		{
			enableInheritance = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether or not the data source's starting node is treated as the "current" node or "trimming" node when applying trimming options.</summary>
	[Category("Behavior")]
	public bool TreatStartingNodeAsCurrent
	{
		get
		{
			return treatStartingNodeAsCurrent;
		}
		set
		{
			treatStartingNodeAsCurrent = value;
		}
	}

	/// <summary>Sets which types to trim if they are not located directly below the current site.</summary>
	[Category("Behavior")]
	public NodeTypes TrimNonCurrentTypes
	{
		get
		{
			return trimNonCurrentTypes;
		}
		set
		{
			trimNonCurrentTypes = value;
		}
	}

	/// <summary>Sets which types to trim if they are not located directly above or directly below the current site.</summary>
	[Category("Behavior")]
	public NodeTypes TrimNonAncestorTypes
	{
		get
		{
			return trimNonAncestorTypes;
		}
		set
		{
			trimNonAncestorTypes = value;
		}
	}

	/// <summary>Sets which types to trim if they are not located above or below the current site.</summary>
	[Category("Behavior")]
	public NodeTypes TrimNonAncestorDescendantTypes
	{
		get
		{
			return trimNonAncestorDescendantTypes;
		}
		set
		{
			trimNonAncestorDescendantTypes = value;
		}
	}

	/// <summary>Gets an object that represents the hierarchical data for this data source.</summary>
	public PortalSiteMapProvider PortalProvider => SwitchableSiteMapProvider.GetUnderlyingProvider(base.Provider) as PortalSiteMapProvider;

	/// <summary>Gets an object representing the context node used for type-based trimming.</summary>
	protected PortalSiteMapNode TrimmingNode
	{
		get
		{
			return trimmingNode;
		}
		set
		{
			trimmingNode = value;
		}
	}

	public Collection<SwitchableProperty> SwitchableProperties => switchableBehavior.SwitchableProperties;

	public string SwitchablePropertiesXml
	{
		get
		{
			return switchableBehavior.SwitchablePropertiesXml;
		}
		set
		{
			switchableBehavior.SwitchablePropertiesXml = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapDataSource" /> object.</summary>
	public PortalSiteMapDataSource()
	{
		switchableBehavior = new SwitchableDataSourceBehavior(this);
	}

	/// <summary>Raises the initialization event.</summary>
	/// <param name="e">A System.EventArgs object representing the information about the initialization event.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		switchableBehavior.AssignProperties(base.Provider);
		base.OnInit(e);
		if (PortalProvider == null || !StartFromCurrentNode)
		{
			return;
		}
		PortalSiteMapNode portalSiteMapNode = (PortalSiteMapNode)base.Provider.CurrentNode;
		if (portalSiteMapNode == null)
		{
			return;
		}
		using (new SPMonitoredScope("PortalSiteMapDataSource: Determining Starting Node", 10u, new SPSqlQueryCounter(), new SPRequestUsageCounter()))
		{
			if (portalSiteMapNode.Type != NodeTypes.Area)
			{
				portalSiteMapNode = portalSiteMapNode.WebNode;
			}
			if (!treatStartingNodeAsCurrent)
			{
				trimmingNode = portalSiteMapNode;
			}
			if (EnableInheritance)
			{
				ICachedArea cachedArea = portalSiteMapNode.WebNode.CachedArea;
				while (cachedArea.Parent != null && cachedArea.GetNavigationNode(PortalProvider).WebNode.InheritNavigation)
				{
					cachedArea = cachedArea.Parent as ICachedArea;
				}
				portalSiteMapNode = cachedArea.GetNavigationNode(PortalProvider);
			}
			if (portalSiteMapNode != null)
			{
				if (treatStartingNodeAsCurrent)
				{
					trimmingNode = portalSiteMapNode;
				}
				if (portalSiteMapNode.WebNode.ShowSiblings && portalSiteMapNode.WebNode.CachedArea.Parent != null)
				{
					ICachedArea cachedArea2 = portalSiteMapNode.WebNode.CachedArea.Parent as ICachedArea;
					portalSiteMapNode = cachedArea2.GetNavigationNode(PortalProvider);
				}
				StartFromCurrentNode = false;
				StartingNodeUrl = portalSiteMapNode.Key;
			}
			else
			{
				trimmingNode = null;
			}
		}
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalHierarchicalDataSourceView" />.</summary>
	/// <param name="viewPath">A string representing the path from which to generate the hierarchical view.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override HierarchicalDataSourceView GetHierarchicalView(string viewPath)
	{
		if (PortalProvider == null)
		{
			return base.GetHierarchicalView(viewPath);
		}
		return new PortalHierarchicalDataSourceView(this, (SiteMapHierarchicalDataSourceView)base.GetHierarchicalView(viewPath));
	}

	/// <summary>Trims nodes that returned by the data source.</summary>
	/// <param name="data">The <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalHierarchyData" /> object that represents a particular item in navigation.</param>
	protected internal virtual void TrimNode(PortalHierarchyData data)
	{
		PortalSiteMapNode portalSiteMapNode = data.PortalSiteMapNode;
		if (data == null || trimmingNode == null || portalSiteMapNode.Type == NodeTypes.Error || (TrimNonCurrentTypes == NodeTypes.None && TrimNonAncestorTypes == NodeTypes.None && TrimNonAncestorDescendantTypes == NodeTypes.None && PortalProvider.NavigationType != PortalNavigationType.Current))
		{
			return;
		}
		PortalSiteMapNode portalSiteMapNode2 = trimmingNode;
		bool flag = portalSiteMapNode.IsDescendantOf(portalSiteMapNode2);
		bool flag2 = (flag ? (!flag) : portalSiteMapNode2.IsDescendantOf(portalSiteMapNode));
		if ((portalSiteMapNode.Type & trimNonCurrentTypes) > NodeTypes.None)
		{
			if (portalSiteMapNode.WebNode.Key != portalSiteMapNode2.Key)
			{
				data.ShowNode = false;
				data.ShowChildren = false;
			}
		}
		else if ((portalSiteMapNode.Type & trimNonAncestorTypes) > NodeTypes.None)
		{
			if (!flag2 && portalSiteMapNode.WebNode.Key != portalSiteMapNode2.Key)
			{
				data.ShowNode = false;
				data.ShowChildren = false;
			}
		}
		else if ((portalSiteMapNode.Type & trimNonAncestorDescendantTypes) > NodeTypes.None && !flag2 && !flag)
		{
			data.ShowNode = false;
			data.ShowChildren = false;
		}
		if (data.ShowNode && portalSiteMapNode2.WebNode.ShowSiblings && !flag2 && !flag)
		{
			if (portalSiteMapNode.ParentNode.Key != portalSiteMapNode2.ParentNode.Key)
			{
				data.ShowNode = false;
				data.ShowChildren = false;
			}
			else if (portalSiteMapNode2.Key != portalSiteMapNode.Key)
			{
				data.ShowNode = true;
				data.ShowChildren = false;
			}
		}
	}
}
