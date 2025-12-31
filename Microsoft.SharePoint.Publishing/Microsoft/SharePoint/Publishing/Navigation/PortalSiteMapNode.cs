using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Specifies the base class for the nodes returned by the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalSiteMapNode : SiteMapNode
{
	internal const int TopNavigationNodeId = 1002;

	internal const int QuickLaunchNodeId = 1025;

	internal const string NodeTypeKey = "NodeType";

	internal const string TargetKey = "Target";

	internal const string AudienceKey = "Audience";

	internal const string CreatedDateKey = "CreatedDate";

	internal const string LastModifiedDateKey = "LastModifiedDate";

	internal const string QuickIdKey = "QuickId";

	internal const string UpdatingNodeKey = "UpdatingNode";

	/// <summary>Specifies a field that contains a value that determines the type of this PortalSiteMapNode object.</summary>
	protected NodeTypes type;

	/// <summary>Specifies the field that contains a string that represents the URL of this PortalSiteMapNode object.</summary>
	protected string internalUrl;

	/// <summary>Specifies the field that contains a string that represents the title of this PortalSiteMapNode object.</summary>
	protected string internalTitle;

	/// <summary>Specifies a field that contains a DateTime value that represents the creation date for this PortalSiteMapNode object.</summary>
	protected DateTime createdDate;

	/// <summary>Specifies a field that contains a DateTime value that represents the date of the last modification of this PortalSiteMapNode object.</summary>
	protected DateTime lastModifiedDate;

	/// <summary>Specifies a field that contains a string that represents the audience to display this PortalSiteMapNode object to.</summary>
	protected string audience;

	private object descendantCacheLock = new object();

	private Dictionary<string, bool> descendantCache = new Dictionary<string, bool>();

	/// <summary>Specifies a field that contains the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalWebSiteMapNode" /> object that represents the Web site that owns this node in navigation.</summary>
	protected PortalWebSiteMapNode webNode;

	/// <summary>Specifies a cached collection of the child navigation nodes.</summary>
	protected SiteMapNodeCollection navigationChildren;

	/// <summary>Gets a new instance of the <see cref="P:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object when the current PortalSiteMapNode object is invalidated.</summary>
	/// <returns>A new instance of the PortalSiteMapNode object.</returns>
	public PortalSiteMapProvider PortalProvider => base.Provider as PortalSiteMapProvider;

	/// <summary>Gets a new instance of the <see cref="P:Microsoft.SharePoint.Publishing.Navigation.PortalWebSiteMapNode" /> object when the current PortalWebSiteMapNode instance is invalidated.</summary>
	/// <returns>Gets an object that represents a map node.</returns>
	public PortalWebSiteMapNode WebNode => webNode;

	/// <summary>Gets the GUID of the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalWebSiteMapNode" /> object to which this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object is associated.</summary>
	/// <returns>The GUID of the PortalWebSiteMapNode object to which this PortalSiteMapNode is associated.</returns>
	public virtual Guid WebId => webNode.UniqueId;

	internal virtual string QuickId => null;

	/// <summary>Gets the type of this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalWebSiteNode" /> object.</summary>
	public NodeTypes Type => type;

	/// <summary>Gets a string representing the _target property on the link rendered to represent this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>The string representing the _target property on the link rendered to represent this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</returns>
	public string Target => this["Target"];

	/// <summary>Gets a string that represents the audience to display this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object to. </summary>
	/// <returns>The string that represents the audience to display this PortalSiteMapNode object to.</returns>
	public virtual string Audience => audience;

	/// <summary>Gets the date and time of creations for this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>The date and time of creations for this PortalSiteMapNode object.</returns>
	public virtual DateTime CreatedDate => createdDate;

	/// <summary>Gets the date and time of the last modification for this <see cref="P:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>The date and time of the last modification for this PortalSiteMapNode object.</returns>
	public virtual DateTime LastModifiedDate => lastModifiedDate;

	/// <summary>Gets whether this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object should be displayed in navigation.</summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> is visible; otherwise, false.</returns>
	public virtual bool IsVisible => true;

	/// <summary>Gets the title of this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>The title of this object without encoding, even if encoding is specified on the provider.</returns>
	public virtual string InternalTitle => internalTitle;

	/// <summary>Gets the internal or canonical URL for this <see cref="Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>The internal or canonical URL of this PortalSiteMapNode.</returns>
	public virtual string InternalUrl => internalUrl;

	/// <summary>Gets a value that indicates whether this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object has children.</summary>
	/// <returns>true if children exist; otherwise, false.</returns>
	public override bool HasChildNodes
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if ((Type & (NodeTypes.Area | NodeTypes.Heading | NodeTypes.Custom)) > NodeTypes.None)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> class.</summary>
	/// <param name="webNode">The <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalWebSiteMapNode" /> object that represents the Web site that owns this node in navigation.</param>
	/// <param name="key">A string used to identify this PortalWebSiteMapNode.</param>
	/// <param name="type">The type of the PortalWebSiteMapNode object.</param>
	/// <param name="url">The URL of the PortalWebSiteMapNode object, usually the destination of a link when rendered by a user interface (UI) control.</param>
	/// <param name="title">The title of the PortalWebSiteMapNode object, usually the displayed label of a link when it is rendered by a UI control.</param>
	/// <param name="description">The description of the PortalWebSiteMapNode object, displayed as a tool tip by some UI controls.</param>
	public PortalSiteMapNode(PortalWebSiteMapNode webNode, string key, NodeTypes type, string url, string title, string description)
		: this(webNode?.PortalProvider, webNode, key, type, url, title, description)
	{
	}

	internal PortalSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode, string key, NodeTypes type, string url, string title, string description)
		: base(provider, key, url, provider.EncodeOutput ? SPHttpUtility.HtmlEncode(title) : title, description)
	{
		this.webNode = webNode;
		internalUrl = url;
		internalTitle = title;
		this.type = type;
	}

	internal PortalSiteMapNode(PortalSiteMapProvider provider, string id, string title, string type, string created, string modified)
		: base(provider, id, string.Empty, title)
	{
		this.type = (NodeTypes)Enum.Parse(typeof(NodeTypes), type);
		createdDate = DateTime.Parse(created, CultureInfo.InvariantCulture);
		lastModifiedDate = DateTime.Parse(modified, CultureInfo.InvariantCulture);
	}

	/// <summary>Sets the visibility status of the PortalSiteMapNode object.</summary>
	/// <param name="contextWeb">An SPWeb object that represents the current context.</param>
	public virtual bool IsAccessibleToUser(SPWeb contextWeb)
	{
		return true;
	}

	/// <summary>Specifies the main entry node to get to this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object's navigation parent node.</summary>
	/// <returns>The entry node into this PortalSiteMapNode object's navigation parent node.</returns>
	public virtual PortalSiteMapNode GetNavigationParent()
	{
		return WebNode;
	}

	public virtual void SetParentNode(PortalSiteMapNode parent)
	{
	}

	/// <summary>Specifies the main entry point to get this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object's child navigation node.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.SiteMapNodeCollection" /> object containing this node's child navigation nodes.</returns>
	/// <param name="includedHiddenTypes">The node types to return even if the nodes are hidden.</param>
	public virtual SiteMapNodeCollection GetNavigationChildren(NodeTypes includedHiddenTypes)
	{
		NodeTypes nodeTypes = NodeTypes.None;
		PortalSiteMapProvider portalProvider = PortalProvider;
		if (portalProvider != null && WebNode != null)
		{
			if (portalProvider.IncludeSubSites == PortalSiteMapProvider.IncludeOption.Always || (portalProvider.IncludeSubSites == PortalSiteMapProvider.IncludeOption.PerWeb && WebNode.IncludeSubSites))
			{
				nodeTypes |= NodeTypes.Area;
			}
			if (portalProvider.IncludePages == PortalSiteMapProvider.IncludeOption.Always || (portalProvider.IncludePages == PortalSiteMapProvider.IncludeOption.PerWeb && WebNode.IncludePages))
			{
				nodeTypes |= NodeTypes.Page;
			}
			if (portalProvider.IncludeHeadings)
			{
				nodeTypes |= NodeTypes.Heading;
			}
			if (portalProvider.IncludeAuthoredLinks)
			{
				nodeTypes |= NodeTypes.AuthoredLink;
			}
		}
		return GetNavigationChildren(nodeTypes, includedHiddenTypes, OrderingMethod.Manual, AutomaticSortingMethod.Title, ascending: true, -1);
	}

	/// <summary>Specifies the main entry point to get this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapMode" /> child navigation node.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.NavigationSiteMapNodeCollection" /> object containing this node's child navigation nodes.</returns>
	/// <param name="includedTypes">The node types to return.</param>
	/// <param name="includedHiddenTypes">The node types to return even if the nodes are hidden.</param>
	/// <param name="ordering">The method to use to order the nodes.</param>
	/// <param name="method">The type to use when sorting automatically.</param>
	/// <param name="ascending">true to sort in ascending order; otherwise, false.</param>
	/// <param name="lcid">The locale identifier (ID) to use when sorting automatically .</param>
	public virtual SiteMapNodeCollection GetNavigationChildren(NodeTypes includedTypes, NodeTypes includedHiddenTypes, OrderingMethod ordering, AutomaticSortingMethod method, bool ascending, int lcid)
	{
		return GetNavigationChildren(includedTypes, includedHiddenTypes, trimmingEnabled: true, ordering, method, ascending, lcid);
	}

	internal SiteMapNodeCollection GetNavigationChildren(NodeTypes includedTypes, NodeTypes includedHiddenTypes, bool trimmingEnabled, OrderingMethod ordering, AutomaticSortingMethod method, bool ascending, int lcid)
	{
		SiteNavigationSettings siteNavigationSettings = SiteNavigationSettings.GetSiteNavigationSettings(PortalProvider.CurrentSite);
		if (!siteNavigationSettings.NavigationEnabled)
		{
			return PortalSiteMapProvider.EmptyCollection;
		}
		if (!PopulateNavigationChildren(includedTypes))
		{
			return PortalSiteMapProvider.EmptyCollection;
		}
		AudienceLoader audienceLoader = null;
		if (PortalProvider.EnableAudienceTargeting && siteNavigationSettings.AudienceTargetingEnabled && trimmingEnabled)
		{
			audienceLoader = AudienceLoader.GetAudienceLoader();
		}
		bool flattenHeadings = PortalProvider.FlattenHeadings;
		List<PortalSiteMapNode> list = new List<PortalSiteMapNode>(navigationChildren.Count / 2);
		PortalSiteMapNode portalSiteMapNode = (PortalSiteMapNode)base.Provider.CurrentNode;
		PortalWebSiteMapNode portalWebSiteMapNode = portalSiteMapNode.WebNode;
		bool flag = ((portalWebSiteMapNode.ShowSiblings && base.Key == portalWebSiteMapNode.ParentNode.Key) ? true : false);
		foreach (PortalSiteMapNode navigationChild in navigationChildren)
		{
			PortalSiteMapNode portalSiteMapNode3 = null;
			portalSiteMapNode3 = ((!(navigationChild is ProxySiteMapNode proxySiteMapNode)) ? navigationChild : proxySiteMapNode.ReferencedNode);
			if (portalSiteMapNode3 == null)
			{
				continue;
			}
			bool flag2 = (includedTypes & portalSiteMapNode3.Type) > NodeTypes.None && ((includedHiddenTypes & portalSiteMapNode3.Type) > NodeTypes.None || PortalSiteMapProvider.EditableSiteMapProviderEditMode || portalSiteMapNode3.IsVisible) && (!PortalProvider.SecurityTrimmingEnabled || !siteNavigationSettings.SecurityTrimmingEnabled || !trimmingEnabled || portalSiteMapNode3.IsAccessibleToUser(PortalProvider.CurrentWeb)) && (audienceLoader == null || AudienceManager.IsCurrentUserInAudienceOf(audienceLoader, portalSiteMapNode3.Audience, showUntargetedAudience: true));
			bool flag3 = portalSiteMapNode3.Key == portalWebSiteMapNode.Key;
			if (!flag2 && (!flag || !flag3))
			{
				continue;
			}
			flag = flag && !flag3;
			if (flattenHeadings && portalSiteMapNode3.Type == NodeTypes.Heading)
			{
				SiteMapNodeCollection siteMapNodeCollection = portalSiteMapNode3.GetNavigationChildren(includedTypes, includedHiddenTypes, ordering, method, ascending, lcid);
				foreach (PortalSiteMapNode item in siteMapNodeCollection)
				{
					list.Add(item);
				}
			}
			else
			{
				list.Add(portalSiteMapNode3);
			}
		}
		if (flag)
		{
			list.Add(portalWebSiteMapNode);
		}
		if (ordering != OrderingMethod.Manual)
		{
			NavigationComparer navigationComparer = new NavigationComparer(ordering, method, ascending, lcid);
			navigationComparer.SortNavigationNodes(list);
		}
		return new SiteMapNodeCollection(list.ToArray());
	}

	/// <summary>Populates the child node cache when overriden in derived classes.</summary>
	/// <returns>true if the operation was successful; otherwise, false.</returns>
	/// <param name="includedTypes">A NodeTypes object representing the included types.</param>
	protected internal virtual bool PopulateNavigationChildren(NodeTypes includedTypes)
	{
		return false;
	}

	/// <summary>Determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> is a descendant of the supplied node, and caches the result.</summary>
	/// <returns>true if this SiteMapNode is a descendant of the supplied node; otherwise, false.</returns>
	/// <param name="node">The node from which this SiteMapNode might descend.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override bool IsDescendantOf(SiteMapNode node)
	{
		bool value = false;
		try
		{
			if (node is PortalSiteMapNode portalSiteMapNode && !descendantCache.TryGetValue(portalSiteMapNode.Key, out value))
			{
				lock (descendantCacheLock)
				{
					if (!descendantCache.TryGetValue(portalSiteMapNode.Key, out value))
					{
						PortalSiteMapNode portalSiteMapNode2 = (PortalSiteMapNode)ParentNode;
						value = portalSiteMapNode2 != null && (portalSiteMapNode.Key == portalSiteMapNode2.Key || portalSiteMapNode2.IsDescendantOf(node));
						descendantCache.Add(portalSiteMapNode.Key, value);
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947156588u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Something went wrong trying to fetch/record descendant relationship between: {0} and: {1}. Error: {2}", Url, node.Url, ex.Message);
			throw;
		}
		return value;
	}
}
