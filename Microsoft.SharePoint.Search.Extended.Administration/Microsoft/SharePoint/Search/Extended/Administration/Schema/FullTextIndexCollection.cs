using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface FullTextIndexCollection : IEnumerable<FullTextIndex>, IEnumerable
{
	FullTextIndex this[string name] { get; }

	FullTextIndex Create(string name, string description);

	FullTextIndex Create(string name, string description, bool stemmingEnabled, bool deleteDisallowed);

	bool Contains(string name);
}
