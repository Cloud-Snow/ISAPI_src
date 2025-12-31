using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.UserProfileServerAction))]
[Guid("51C06816-4894-43CB-85CD-1A84D7CC4786")]
[TargetSchemaVersion("15.0.0.0")]
[TargetUpgradableObject(typeof(SPServer))]
internal sealed class UserProfileServerSequence : SPPersistedObjectSequence
{
	public override bool PlaceHolderSequence => 0 == base.Actions.Count;
}
