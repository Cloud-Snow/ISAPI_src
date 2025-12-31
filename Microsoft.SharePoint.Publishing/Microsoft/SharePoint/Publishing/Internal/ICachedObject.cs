using System;
using Microsoft.SharePoint.Publishing.Navigation;

namespace Microsoft.SharePoint.Publishing.Internal;

internal interface ICachedObject : IDisposable, ICacheAble
{
	string ParentID { get; }

	ICachedObject Parent { get; }

	string Url { get; }

	ICachedObjectFactory ObjectFactory { get; }

	Guid UniqueId { get; }

	Guid ScopeId { get; }

	string Title { get; }

	NodeTypes Type { get; }

	string Description { get; }

	Guid WebId { get; }

	DateTime LastModifiedDate { get; }

	string ID { get; }

	DateTime CreatedDate { get; }

	string Audience { get; }

	bool IncludeInCurrentNavigation { get; }

	bool IncludeInGlobalNavigation { get; }

	CachedUserResource TitleResource { get; }

	long EstimatedSize { get; }

	string AreaId { get; }

	bool UserHasRights(SPWeb contextWeb, SPBasePermissions permMask = SPBasePermissions.ViewListItems);

	SPBasePermissions GetEffectivePermissions(SPWeb contextWeb);

	PortalSiteMapNode GetNavigationNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode = null, bool useCache = true);

	void AdjustEstimatedSize(object value);

	void AdjustEstimatedSize(long change, bool updateCacheTotal);

	CacheReference GetCacheReference();

	PortalSiteMapNode CreateSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode);
}
