using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(StateDatabaseAction))]
[BackwardsCompatibleSchemaVersion("15.0.0.0")]
[Guid("2DC7EAFF-BB55-432a-9F09-75E0EF03F7D2")]
[TargetSchemaVersion("15.0.0.0")]
[TargetUpgradableObject(typeof(StateDatabase))]
internal sealed class StateDatabaseSequence : SPDatabaseSequence
{
	public override bool PlaceHolderSequence => true;

	protected override string DatabaseConnectionString => UpgradingStateDatabase.DatabaseConnectionString;

	internal StateDatabase UpgradingStateDatabase => (StateDatabase)base.UpgradableObject;
}
