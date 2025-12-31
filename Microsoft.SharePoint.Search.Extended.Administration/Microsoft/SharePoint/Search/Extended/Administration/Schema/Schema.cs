using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface Schema
{
	ManagedPropertyCollection AllManagedProperties { get; }

	CategoryCollection AllCategories { get; }

	FullTextIndexCollection AllFullTextIndecies { get; }

	RankProfileCollection AllRankProfiles { get; }

	IEnumerable<CrawledProperty> QueryCrawledProperties(string filter, int offset, int count);
}
