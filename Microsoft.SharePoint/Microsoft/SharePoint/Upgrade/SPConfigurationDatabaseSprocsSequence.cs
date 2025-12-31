using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Upgrade;

[ActionBaseType(typeof(SPConfigurationDatabaseSprocsAction))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[Guid("DB9FF490-74DB-418E-AEFC-6F4230C7CDD7")]
[Phase(1)]
[TargetSchemaVersion("16.0.2.0")]
[TargetUpgradableObject(typeof(SPConfigurationDatabase))]
internal sealed class SPConfigurationDatabaseSprocsSequence : SPWssDatabaseSprocsSequence
{
	internal const string SupportsSingletonSubscriptionLookups = "16.0.1.0";

	internal const string SupportsGetTimerTargetInstanceId = "16.0.2.0";

	protected override string SqlFilePath => Microsoft.SharePoint.Utilities.SPUtility.GetCurrentGenericSetupPath(SPConstant.SqlFileMapping[1]);
}
