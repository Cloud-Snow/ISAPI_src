using System.Security.Permissions;
using Microsoft.SharePoint;

namespace Microsoft.Office.DocumentManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DocIdHandler : SPItemEventReceiver
{
	public override void ItemAdded(SPItemEventProperties properties)
	{
		ItemChangedInternal(properties, fOverwrite: true);
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		ItemChangedInternal(properties, fOverwrite: false);
	}

	public override void ItemCheckedIn(SPItemEventProperties properties)
	{
		ItemChangedInternal(properties, fOverwrite: false);
	}

	public override void ItemUncheckedOut(SPItemEventProperties properties)
	{
		ItemChangedInternal(properties, fOverwrite: false);
	}

	private static void ItemChangedInternal(SPItemEventProperties properties, bool fOverwrite)
	{
		DocumentId.ItemChangedInternal(properties, fOverwrite);
	}
}
