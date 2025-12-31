using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>The <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> class for list items.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalListItemSiteMapNode : CachedObjectSiteMapNode
{
	internal ICachedListItem CachedListItem => (ICachedListItem)base.CachedObject;

	/// <summary>Indexer into field data by field name.</summary>
	/// <returns>A reference to the object that is the field value.</returns>
	/// <param name="index"></param>
	public new object this[string index]
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return CachedListItem[index];
		}
	}

	/// <summary>Indexer into field data by field ID.</summary>
	/// <returns>A reference to the object that is the field value.</returns>
	/// <param name="index"></param>
	public object this[Guid index] => CachedListItem[index];

	internal PortalListItemSiteMapNode(PortalWebSiteMapNode webNode, ICachedListItem cachedListItem)
		: base(webNode, cachedListItem)
	{
	}
}
