using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class UpgradeAssemblyManifest : IAssemblyManifest
{
	internal static readonly Type[] s_rgTypes = new Type[11]
	{
		typeof(Microsoft.Office.Server.Upgrade.UserProfileFarmSequence),
		typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseSequence),
		typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionSequence),
		typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionSprocsSequence),
		typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseCommonSprocsSequence),
		typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseNewSprocsSequence),
		typeof(Microsoft.Office.Server.Upgrade.UserProfileServerSequence),
		typeof(Microsoft.Office.Server.Upgrade.SocialDatabaseSequence),
		typeof(Microsoft.Office.Server.Upgrade.SocialDatabaseSprocsSequence),
		typeof(Microsoft.Office.Server.Upgrade.UserProfileApplicationSequence),
		typeof(Microsoft.Office.Server.Upgrade.UserProfileApplicationProxySequence)
	};

	public IList<Type> Delegates => s_rgTypes;
}
