using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.31.0")]
internal class UpdateLimitCheckInProcsNoNullCheck : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Update limit checks from tenant to siteCollection, no null check.";

	public override void Upgrade()
	{
		base.Log.DebugTag(8795802u, string.Format(CultureInfo.InvariantCulture, "{0} on database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
	}
}
