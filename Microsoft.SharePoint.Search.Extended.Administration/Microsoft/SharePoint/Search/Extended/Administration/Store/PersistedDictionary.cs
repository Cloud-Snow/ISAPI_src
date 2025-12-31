using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Store;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface PersistedDictionary : IDictionary<string, string>, ICollection<KeyValuePair<string, string>>, IEnumerable<KeyValuePair<string, string>>, IEnumerable
{
	string Name { get; set; }

	IEnumerator<KeyValuePair<string, string>> GetEnumerator(SortDirection direction, int offset, int count);

	bool IsDirty();

	void SetDirty();

	ReadOnlyCollection<KeyValuePair<string, string>> GetEntriesAndSetClean();
}
