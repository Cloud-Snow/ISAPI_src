using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[Obsolete("This interface should not be used")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface QueryContext
{
	ICollection<string> GetValues(string key);

	void AddValue(string key, string value);

	bool ContainsValue(string key, string value);

	bool ContainsKey(string key);
}
