using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Represents the base class for any node types, based on cached representations of Microsoft SharePoint Foundation objects.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CachedObjectSiteMapNode : PortalSiteMapNode
{
	private ICachedObject cachedObject;

	/// <summary>Stores the GUID of the CachedObjectSiteMapNode object.</summary>
	protected Guid uniqueId;

	public override string Title
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if (!base.PortalProvider.EncodeOutput)
			{
				return cachedObject.Title;
			}
			return SPHttpUtility.HtmlEncode(cachedObject.Title);
		}
	}

	public override string InternalTitle
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return cachedObject.Title;
		}
	}

	public override string Description
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return cachedObject.Description;
		}
	}

	internal ICachedObject CachedObject => cachedObject;

	/// <summary>Gets the audience associated with the CachedObjectSiteMapNode object.</summary>
	/// <returns>A string that specifies the audience associated with the CachedObjectSiteMapNode object.</returns>
	public override string Audience => CachedObject.Audience;

	public override DateTime LastModifiedDate
	{
		get
		{
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.StructuredNavigationPerformance) && lastModifiedDate == DateTime.MinValue)
			{
				lastModifiedDate = cachedObject.LastModifiedDate;
			}
			return base.LastModifiedDate;
		}
	}

	/// <summary>Gets a value that indicates if the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.CachedObjectSiteMapNode" /> is visible.</summary>
	/// <returns>True if the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.CachedObjectSiteMapNode" /> is visible; otherwise, False. </returns>
	public override bool IsVisible
	{
		get
		{
			if (base.PortalProvider.NavigationType != PortalNavigationType.Global && (base.PortalProvider.NavigationType != PortalNavigationType.Combined || base.WebNode.InheritNavigation))
			{
				return CachedObject.IncludeInCurrentNavigation;
			}
			return CachedObject.IncludeInGlobalNavigation;
		}
	}

	internal virtual ProxySiteMapNode ProxyNode
	{
		get
		{
			ProxySiteMapNode value = null;
			if (base.WebNode.IdToProxyNodeMap != null)
			{
				base.WebNode.IdToProxyNodeMap.TryGetValue(CachedObject.UniqueId, out value);
			}
			return value;
		}
	}

	internal override string QuickId
	{
		get
		{
			ProxySiteMapNode proxyNode = ProxyNode;
			if (proxyNode != null)
			{
				return string.Concat(UniqueId, ",", proxyNode.NodeId);
			}
			return base.QuickId;
		}
	}

	/// <summary>Gets the Unique ID (GUID) of this Microsoft SharePoint Foundation object.</summary>
	public Guid UniqueId => uniqueId;

	internal CachedObjectSiteMapNode(PortalWebSiteMapNode webNode, ICachedObject cachedObject)
		: base(webNode, webNode.PortalProvider.RequireUniqueKeysForNodes ? cachedObject.ID : cachedObject.Url, cachedObject.Type, cachedObject.Url, cachedObject.Title, cachedObject.Description)
	{
		this.cachedObject = cachedObject;
		internalUrl = cachedObject.Url;
		createdDate = cachedObject.CreatedDate;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.StructuredNavigationPerformance))
		{
			lastModifiedDate = DateTime.MinValue;
		}
		else
		{
			lastModifiedDate = cachedObject.LastModifiedDate;
		}
		uniqueId = cachedObject.UniqueId;
	}

	internal CachedObjectSiteMapNode(PortalSiteMapProvider provider, ICachedArea cachedArea)
		: base(provider, null, cachedArea.ID, cachedArea.Type, cachedArea.Url, string.Empty, string.Empty)
	{
		cachedObject = cachedArea;
		internalUrl = cachedArea.Url;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.StructuredNavigationPerformance))
		{
			lastModifiedDate = DateTime.MinValue;
		}
		else
		{
			lastModifiedDate = cachedArea.LastModifiedDate;
		}
		createdDate = cachedArea.CreatedDate;
		uniqueId = cachedArea.UniqueId;
	}

	/// <summary>Sets a value indicating whether the specified site map node can be viewed by the user.</summary>
	/// <returns>true if the CachedObjectSiteMapNode object is accessible to the user; otherwise, false.</returns>
	/// <param name="contextWeb">An SPWeb object representing the current HTTP context.</param>
	public override bool IsAccessibleToUser(SPWeb contextWeb)
	{
		return base.PortalProvider.UserHasRightsToCachedObject(CachedObject, contextWeb);
	}

	/// <summary>Specifies the main entry node to get to this CachedObjectSiteMapNode object's navigation parent node.</summary>
	public override PortalSiteMapNode GetNavigationParent()
	{
		PortalSiteMapNode portalSiteMapNode = null;
		ProxySiteMapNode proxyNode = ProxyNode;
		if (proxyNode != null)
		{
			return proxyNode.GetNavigationParent();
		}
		return base.WebNode;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="includeTypes"></param>
	protected internal override bool PopulateNavigationChildren(NodeTypes includeTypes)
	{
		navigationChildren = PortalSiteMapProvider.EmptyCollection;
		return true;
	}
}
