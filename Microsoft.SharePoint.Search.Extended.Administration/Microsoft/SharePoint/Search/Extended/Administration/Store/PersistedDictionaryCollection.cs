using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Store;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface PersistedDictionaryCollection : ICollection<PersistedDictionary>, IEnumerable<PersistedDictionary>, IEnumerable
{
	PersistedDictionary this[string storeName] { get; }

	bool Contains(string storeName);

	PersistedDictionary Add(string storeName);

	bool Remove(string storeName);

	IEnumerator<PersistedDictionary> GetEnumerator(SortField sortField, SortDirection direction, int offset, int count);
}
