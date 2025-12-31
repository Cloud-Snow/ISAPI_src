using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface Synonym : SearchSetting, Describable, Identifiable, IComparable<Synonym>
{
	string Term { get; set; }

	SynonymExpansionType ExpansionType { get; }
}
