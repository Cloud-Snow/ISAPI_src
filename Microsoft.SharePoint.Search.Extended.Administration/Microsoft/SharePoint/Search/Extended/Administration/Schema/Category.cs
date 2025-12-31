using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface Category
{
	int CrawledPropertyCount { get; }

	bool DiscoverNewProperties { get; set; }

	bool MapToContents { get; set; }

	string Name { get; set; }

	CrawledProperty CreateCrawledProperty(string propertyName, Guid propset, int variantType);

	void Delete();

	void DeleteUnmappedProperties();

	IEnumerable<CrawledProperty> GetUnmappedCrawledProperties();

	IEnumerable<CrawledProperty> GetAllCrawledProperties();

	CrawledProperty GetCrawledProperty(Guid Propset, string CrawledPropertyName, int VariantType);

	IEnumerable<CrawledProperty> QueryCrawledProperties(string filter, int offset, int count);

	PropsetMappingCollection GetPropsetMappings();

	void SetPropsetMappings(PropsetMappingCollection propsetMappingCollection);

	void Update();
}
