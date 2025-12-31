using System.Runtime.InteropServices;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Word.Server.Service.Upgrade;

[ActionBaseType(typeof(QueueDatabaseAction))]
[BackwardsCompatibleSchemaVersion("15.0.0.0")]
[Guid("DC915D52-DEBD-4326-81B2-C2997DC47CDD")]
[TargetSchemaVersion("15.0.0.0")]
[TargetUpgradableObject(typeof(QueueDatabase))]
internal sealed class QueueDatabaseSequence : SPDatabaseSequence
{
	protected override string DatabaseConnectionString => QueueDatabase.DatabaseConnectionString;

	internal string ConnectionString => DatabaseConnectionString;

	private QueueDatabase QueueDatabase => (QueueDatabase)base.UpgradableObject;

	public override void Upgrade()
	{
		base.Upgrade();
		string currentGenericSetupPath = SPUtility.GetCurrentGenericSetupPath("Template\\sql\\WordServer.sql");
		SqlSession session = SqlSession.GetSession(DatabaseConnectionString);
		session.ExecuteScript(currentGenericSetupPath);
	}
}
