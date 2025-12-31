using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface LinguisticsCollection<T> : ICollection<T>, IEnumerable<T>, IEnumerable
{
	IEnumerator<T> GetEnumerator(SortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<T> GetEnumerator(SortField sortField, SortDirection sortDirection);

	IEnumerator<T> GetEnumerator(SortField term);

	IEnumerator<T> GetEnumerator(int offset, int count);
}
