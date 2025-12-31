using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.UserProfileFarmAction))]
[Guid("66D56E1C-50B2-482E-AF1A-7DD7BA0B72CC")]
[Phase(0)]
[TargetSchemaVersion("15.0.0.0")]
[TargetUpgradableObject(typeof(SPFarm))]
internal class UserProfileFarmSequence : SPPersistedObjectSequence
{
	public override bool PlaceHolderSequence => 0 == base.Actions.Count;
}
