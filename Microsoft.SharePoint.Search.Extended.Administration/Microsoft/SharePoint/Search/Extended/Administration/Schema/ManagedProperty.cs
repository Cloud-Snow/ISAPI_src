using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ManagedProperty
{
	string Name { get; }

	string Description { get; set; }

	ManagedType Type { get; }

	bool Queryable { get; set; }

	ManagedPropertySortableType SortableType { get; set; }

	bool StemmingEnabled { get; set; }

	int MaxIndexSize { get; set; }

	int MaxResultSize { get; set; }

	bool DeleteDisallowed { get; }

	bool MappingDisallowed { get; }

	bool RefinementEnabled { get; set; }

	int DecimalPlaces { get; set; }

	SummaryType SummaryType { get; set; }

	bool SubstringEnabled { get; set; }

	bool MergeCrawledProperties { get; set; }

	bool IsMapped { get; set; }

	ManagedProperty GetResultFallBack();

	void SetResultFallBack(ManagedProperty ResultFallBack);

	void Delete();

	void Update();

	CrawledPropertyMapping GetCrawledPropertyMappings();

	void SetCrawledPropertyMappings(CrawledPropertyMapping cpm);

	RefinerConfiguration GetRefinerConfiguration();

	void SetRefinerConfiguration(RefinerConfiguration refinerConfiguration);

	FullTextIndexMappingCollection GetFullTextIndexMappings();
}
