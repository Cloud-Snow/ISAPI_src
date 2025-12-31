using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.1.1")]
internal class MicroblogTelemetryProviderRegistration : Microsoft.Office.Server.Upgrade.UserProfileApplicationAction
{
	public override string Description => "UserProfileApplication upgrade action to enable microblog telemetry provider.";

	public override void Upgrade()
	{
		Microsoft.Office.Server.Microfeed.SPMicroblogUsageProvider.RegisterUsageDefinition(base.UserProfileApplication);
	}
}
