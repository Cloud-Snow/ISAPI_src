using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Represents the class derived from the PortalSiteMapNode class, used to wrap nodes of type CachedObjectSiteMapNode.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProxySiteMapNode : SPNavigationSiteMapNode
{
	private CacheReference cacheReference;

	/// <summary>Gets the CachedObjectSiteMapNode property that this node wraps or references.</summary>
	/// <returns>A reference to the CachedObjectSiteMapNode property.</returns>
	public CachedObjectSiteMapNode ReferencedNode
	{
		get
		{
			CachedObjectSiteMapNode result = null;
			ICachedObject reference = cacheReference.GetReference(base.PortalProvider.CurrentWeb);
			if (reference != null)
			{
				result = (CachedObjectSiteMapNode)reference.GetNavigationNode(base.WebNode.PortalProvider);
			}
			else
			{
				ULS.SendTraceTag(947156589u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Unable to retrieve the ICachedObject that this ProxySiteMapNode references: {0}. The object was likely deleted.", base.Url);
			}
			return result;
		}
	}

	public override string Audience => ReferencedNode.Audience;

	/// <summary>Gets a value that specifies the creation date for this ProxySiteMapNode object.</summary>
	/// <returns>A DateTime that specifies the creation date for this ProxySiteMapNode object.</returns>
	public override DateTime CreatedDate => ReferencedNode.CreatedDate;

	/// <summary>Gets the date and time of the last modification for this ProxySiteMapNode object.</summary>
	/// <returns>A DateTime value that specifies the date and time of the last modification for this ProxySiteMapNode object.</returns>
	public override DateTime LastModifiedDate => ReferencedNode.LastModifiedDate;

	internal override Guid ObjId => ReferencedNode?.UniqueId ?? base.ObjId;

	internal override string QuickId => string.Concat(ReferencedNode.UniqueId, ",", base.NodeId);

	/// <summary>Gets the GUID of the PortalWebSiteMapNode object to which this ProxySiteMapNode object is associated.</summary>
	/// <returns>A GUID of the PortalWebSiteMapNode object to which this ProxySiteMapNode object is associated.</returns>
	public override Guid WebId => ReferencedNode.WebId;

	/// <summary>Gets a value that indicates whether this ProxySiteMapNode object should be displayed in navigation.</summary>
	/// <returns>true if the object should be displayed in navigation; otherwise,  false.</returns>
	public override bool IsVisible => ReferencedNode.IsVisible;

	/// <summary>Gets or sets the URL of the page that the ProxySiteMapNode object represents.</summary>
	public override string Url
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return ReferencedNode.Url;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			base.Url = value;
		}
	}

	/// <summary>Gets the internal or canonical URL for this ProxySiteMapNode object.</summary>
	/// <returns>Gets a string that specifies the internal or canonical URL for this ProxySiteMapNode object.</returns>
	public override string InternalUrl => ReferencedNode.InternalUrl;

	/// <summary>Gets or sets the title of the ProxySiteMapNode object.</summary>
	/// <returns>A string representing the title of the ProxySiteMapNode object.</returns>
	public override string Title
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return ReferencedNode.Title;
		}
	}

	/// <summary>Gets or sets a description for the ProxySiteMapNode.</summary>
	/// <returns>A string that specifies the description for the ProxySiteMapNode.</returns>
	public override string Description
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return ReferencedNode.Description;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			base.Description = value;
		}
	}

	internal ProxySiteMapNode(PortalWebSiteMapNode webNode, SPNavigationNode node, PortalSiteMapNode parentNode, ICachedObject cachedObject)
		: base(webNode, node, parentNode, cachedObject.Type, cachedObject.Url, cachedObject.Title, cachedObject.Description)
	{
		cacheReference = cachedObject.GetCacheReference();
	}

	internal ProxySiteMapNode(PortalWebSiteMapNode webNode, SPNavigationNode node, PortalSiteMapNode parentNode, string objId, NodeTypes objType)
		: base(webNode, node, parentNode, objType, node.Url, node.Title, null)
	{
		cacheReference = new CacheReference(objId, objType, webNode.CachedArea.ObjectFactory);
	}

	/// <summary>Constructor for ProxySiteMapNode class.</summary>
	/// <param name="webNode">The PortalWebSiteMapNode that represents the Web site that owns this node in navigation.</param>
	/// <param name="parentNode">The parent node of the PortalSiteMapNode node.</param>
	/// <param name="cachedObjectSiteMapNode">The CachedObjectSiteMapNode that should be wrapped by this ProxySiteMapNode constructor.</param>
	public ProxySiteMapNode(PortalWebSiteMapNode webNode, PortalSiteMapNode parentNode, CachedObjectSiteMapNode cachedObjectSiteMapNode)
		: this(webNode, null, parentNode, cachedObjectSiteMapNode?.CachedObject)
	{
	}

	/// <summary>Returns a value indicating whether or not the user specified by the context has permission to access this node (or the object represented by this node). 
	/// </summary>
	/// <param name="contextWeb">An SPWeb object representing the current context.</param>
	public override bool IsAccessibleToUser(SPWeb contextWeb)
	{
		return ReferencedNode.IsAccessibleToUser(contextWeb);
	}

	/// <summary>Specifies the main entry point to get this PortalSiteMapNode object's child navigation node.</summary>
	/// <param name="includedHiddenTypes">A NodeTypes object representing the node types to return even if the nodes are hidden.</param>
	public override SiteMapNodeCollection GetNavigationChildren(NodeTypes includedHiddenTypes)
	{
		return ReferencedNode.GetNavigationChildren(includedHiddenTypes);
	}

	/// <summary>Specifies the main entry point to get this PortalSiteMapNode object's child navigation node.</summary>
	/// <param name="includedTypes">A NodeTypes object representing the node types to return.</param>
	/// <param name="includedHiddenTypes">A NodeTypes object representing the node types to return even if the nodes are hidden.</param>
	/// <param name="ordering">An OrderingMethod enumeration value that specifies the type of ordering to use.</param>
	/// <param name="method">An AutomaticSortingMethod enumeration value that specifies the type of ordering to use during automatic sorting.</param>
	/// <param name="ascending">A Boolean value that specifies whether to return items in ascending order when using automatic sorting.</param>
	/// <param name="lcid">Specifies the locale ID to use if using automatic sorting.
	/// </param>
	public override SiteMapNodeCollection GetNavigationChildren(NodeTypes includedTypes, NodeTypes includedHiddenTypes, OrderingMethod ordering, AutomaticSortingMethod method, bool ascending, int lcid)
	{
		return ReferencedNode.GetNavigationChildren(includedTypes, includedHiddenTypes, ordering, method, ascending, lcid);
	}

	/// <summary>Populates the ProxySiteMapNode object with its child navigation nodes.</summary>
	/// <param name="includedTypes">A NodeTypes object that specifies which nodes to populate.</param>
	protected internal override bool PopulateNavigationChildren(NodeTypes includedTypes)
	{
		return true;
	}
}
