using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.20.0")]
internal class UpdateLimitCheckInProcs : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Update lmit checks from tenant to siteCollection.";

	public override void Upgrade()
	{
		base.Log.DebugTag(8255456u, string.Format(CultureInfo.InvariantCulture, "{0} on database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
	}
}
