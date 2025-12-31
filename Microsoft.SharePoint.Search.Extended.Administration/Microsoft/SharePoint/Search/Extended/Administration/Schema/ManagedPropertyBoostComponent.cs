using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ManagedPropertyBoostComponent
{
	ManagedProperty ManagedPropertyReference { get; }

	string BoostValue { get; set; }

	void Update();

	void Delete();
}
