using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ContextCollection : ICollection<Context>, IEnumerable<Context>, IEnumerable
{
	Context this[string context] { get; }

	Context GetContext(string context);

	Context AddContext(string context);

	Context AddContext(string context, string description);

	void RemoveContext(string context);

	bool ContainsContext(string context);

	IEnumerator<Context> GetEnumerator(ContextSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<Context> GetEnumerator(ContextSortField sortField, SortDirection sortDirection);

	IEnumerator<Context> GetEnumerator(ContextSortField sortField);

	IEnumerator<Context> GetEnumerator(int offset, int count);
}
