using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface TermCollection : ICollection<string>, IEnumerable<string>, IEnumerable
{
	IEnumerator<string> GetEnumerator(SortDirection sortDirection, int offset, int count);

	IEnumerator<string> GetEnumerator(SortDirection sortDirection);

	IEnumerator<string> GetEnumerator(int offset, int count);
}
