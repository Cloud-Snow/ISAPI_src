using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Lists derived from the PortalSiteMapNode class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalListSiteMapNode : CachedObjectSiteMapNode
{
	internal ICachedList CachedList => (ICachedList)base.CachedObject;

	/// <summary>URL of the list's root folder.</summary>
	public string RootFolderUrl => CachedList.RootFolderUrl;

	/// <summary>A particular SPListTemplateType template.</summary>
	public SPListTemplateType ListTemplateType => CachedList.ListTemplateType;

	internal PortalListSiteMapNode(PortalWebSiteMapNode webNode, ICachedList cachedList)
		: base(webNode, cachedList)
	{
	}

	/// <summary>Gets the query associated with a given view that is defined on this list.</summary>
	/// <returns>String that represents the Collaborative Application Markup Language (CAML) query.</returns>
	/// <param name="viewId">ID of the view being queried.</param>
	public string GetQueryForView(Guid viewId)
	{
		return CachedList.GetQueryForView(viewId);
	}
}
