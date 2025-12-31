using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface CategoryCollection : IEnumerable<Category>, IEnumerable
{
	int Count { get; }

	Category this[Guid propset] { get; }

	Category this[string name] { get; }

	bool Contains(Guid propset);

	bool Contains(string name);

	Category Create(string name, Guid propset);
}
