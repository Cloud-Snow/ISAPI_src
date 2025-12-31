using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface QualityComponent
{
	ManagedProperty ManagedPropertyReference { get; }

	int Weight { get; set; }

	void Update();

	void Delete();
}
