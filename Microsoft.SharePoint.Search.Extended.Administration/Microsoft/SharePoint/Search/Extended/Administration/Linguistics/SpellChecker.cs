using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface SpellChecker
{
	string Name { get; }

	Language Language { get; }

	TermCollection Exclusions { get; }
}
