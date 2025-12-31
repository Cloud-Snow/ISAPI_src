using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionAction))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[ContentDatabaseExtension(typeof(ProfileDatabaseExtension))]
[Guid("2dec6a4b-7072-4124-a4b1-1c333208183e")]
[Phase(101)]
[TargetSchemaVersion("16.0.9.0")]
[TargetUpgradableObject(typeof(SPContentDatabase))]
internal sealed class ProfileDatabaseExtensionSequence : SPContentDatabaseExtensionUpgradeSequence
{
	protected override Type ExtensionType => typeof(ProfileDatabaseExtension);
}
