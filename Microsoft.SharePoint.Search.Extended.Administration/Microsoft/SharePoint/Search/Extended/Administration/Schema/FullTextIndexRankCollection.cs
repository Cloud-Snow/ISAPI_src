using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface FullTextIndexRankCollection : IEnumerable<FullTextIndexRankComponent>, IEnumerable
{
	FullTextIndexRankComponent Create(FullTextIndex fullTextIndexReference);
}
