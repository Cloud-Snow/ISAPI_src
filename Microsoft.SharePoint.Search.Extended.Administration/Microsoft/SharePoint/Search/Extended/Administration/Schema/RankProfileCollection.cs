using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface RankProfileCollection : IEnumerable<RankProfile>, IEnumerable
{
	RankProfile this[string Name] { get; }

	RankProfile Create(string Name);

	RankProfile Create(string Name, RankProfile rankProfileTemplate);

	bool Contains(string name);
}
