using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.7.0")]
internal class UpgradeVideoResultItemTypeRuleAndVideoTransformInSettingsDb : Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseAction
{
	public override string Description => "Updates the OOTB video result item type to include CloudVideo contentTypeId, and update video query transform to include CloudVideo as a pre-defined query";

	public override void Upgrade()
	{
		base.Log.DebugTag(6842064u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpdateVideoItemResultTypeRule);
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpdateVideoQueryTransformTemplateToLatest);
	}
}
