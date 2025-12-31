using System.IO;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.94.100")]
internal class ApplyPROFILUP : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "execute PROFILEUP.SQL";

	public override void Upgrade()
	{
		base.Log.DebugTag(3524754u, "Executing database object restore script.");
		base.ProfileDatabase.SqlSession.ExecuteScript(Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "PROFILUP.SQL"));
		base.Log.DebugTag(3524755u, "Finished executing database object restore script.");
	}
}
