using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface FullTextIndexMapping
{
	FullTextIndex FullTextIndex { get; }

	ManagedProperty ManagedProperty { get; }

	int ImportanceLevel { get; }

	void Delete();
}
