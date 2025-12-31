using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface SearchSettingGroupCollection : ICollection<SearchSettingGroup>, IEnumerable<SearchSettingGroup>, IEnumerable
{
	DateTime LastChangedTime { get; }

	SearchSettingGroup this[string name] { get; }

	SearchSettingGroup AddSearchSettingGroup(string name);

	SearchSettingGroup AddSearchSettingGroup(string name, string description);

	SearchSettingGroup GetSearchSettingGroup(string name);

	bool ContainsSearchSettingGroup(string name);

	void RemoveSearchSettingGroup(string name);
}
