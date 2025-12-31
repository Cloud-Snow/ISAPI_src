using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Upgrade;

public abstract class SPContentDatabaseExtensionUpgradeSequence : SPDatabaseSequence
{
	protected abstract Type ExtensionType { get; }

	protected override string DatabaseConnectionString => base.Database.DatabaseConnectionString;

	public override void PostUpgrade()
	{
		SPContentDatabase sPContentDatabase = base.Database as SPContentDatabase;
		SPContentDatabaseExtensionCollection databaseExtensions = sPContentDatabase.DatabaseExtensions;
		if (databaseExtensions.TryGetByType(ExtensionType, out var outExtension))
		{
			ULS.SendTraceTag(3731536u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Medium, "Extension {0} already existed and will not be added in PostUpgrade", ExtensionType.ToString());
		}
		else
		{
			ULS.SendTraceTag(3731537u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Medium, "Extension {0} did not already exist and will be added in PostUpgrade", ExtensionType.ToString());
			outExtension = (SPContentDatabaseExtension)Activator.CreateInstance(ExtensionType);
			databaseExtensions.Add(outExtension);
		}
		if (outExtension.Version != base.TargetSchemaVersion)
		{
			ULS.SendTraceTag(4317442u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Medium, "Updating the Version for Extension {0} to '{1}'", ExtensionType.ToString(), base.TargetSchemaVersion.ToString());
			outExtension.Version = base.TargetSchemaVersion;
			sPContentDatabase.Update(ensure: true);
		}
	}

	internal void SetUpgradeVersion(Guid id, Version version)
	{
		SetVersion(id, version);
	}
}
