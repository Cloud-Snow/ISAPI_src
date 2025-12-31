using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ManagedPropertyCollection : IEnumerable<ManagedProperty>, IEnumerable
{
	ManagedProperty this[string Name] { get; }

	ManagedProperty Create(string Name, string Description, ManagedType type);

	ManagedProperty Create(string Name, string Description, ManagedType type, bool queryable, ManagedPropertySortableType sortableType, bool enableStemming, SummaryType summaryType, bool mappingDisallowed, bool deleteDisallowed);

	bool Contains(string name);
}
