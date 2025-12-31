using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface KeywordCollection : ICollection<Keyword>, IEnumerable<Keyword>, IEnumerable
{
	Keyword this[string term] { get; }

	IEnumerator<Keyword> GetEnumerator(KeywordSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<Keyword> GetEnumerator(KeywordSortField sortField, SortDirection sortDirection);

	IEnumerator<Keyword> GetEnumerator(KeywordSortField sortField);

	IEnumerator<Keyword> GetEnumerator(int offset, int count);

	Keyword GetKeyword(string term);

	Keyword AddKeyword(string term);

	bool ContainsKeyword(string term);

	void RemoveKeyword(string term);
}
