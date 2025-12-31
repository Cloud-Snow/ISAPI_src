using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface CrawledProperty
{
	string CategoryName { get; }

	bool IsMappedToContents { get; set; }

	bool IsNameEnum { get; }

	string Name { get; }

	Guid Propset { get; }

	int VariantType { get; }

	bool IsMultiValued { get; }

	IEnumerable<ManagedProperty> GetMappedManagedProperties();

	void Update();
}
