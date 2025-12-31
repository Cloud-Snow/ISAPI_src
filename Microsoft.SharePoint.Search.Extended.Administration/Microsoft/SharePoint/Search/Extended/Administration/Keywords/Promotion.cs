using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface Promotion : SearchSetting, Describable, Identifiable, IComparable<Promotion>
{
	int BoostValue { get; set; }

	PromotedItemCollection PromotedItems { get; }
}
