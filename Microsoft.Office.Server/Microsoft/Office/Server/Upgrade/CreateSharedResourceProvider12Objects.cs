using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("14.0.1.0")]
internal sealed class CreateSharedResourceProvider12Objects : FarmAction
{
	public override string Description => "Upgrade Shared Service Provider configuration objects";

	public override void Upgrade()
	{
		FarmMigrator.MigrateSharedResourceProviders(base.Log, base.Farm, base.Farm);
	}
}
