using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface FullTextIndex
{
	string Name { get; }

	string Description { get; set; }

	bool StemmingEnabled { get; set; }

	bool isDefault { get; }

	bool DeleteDisallowed { get; }

	void MakeDefault();

	void Delete();

	void Update();

	IEnumerable<ManagedProperty> GetMappingsForLevel(int importanceLevel);
}
