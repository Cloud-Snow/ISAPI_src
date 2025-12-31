using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface KeyValueAtomicContextExpression : AtomicContextExpression, ContextExpression, Describable, Identifiable
{
	string Key { get; set; }

	string Value { get; set; }
}
