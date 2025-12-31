using System.Globalization;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.181.0")]
internal class SiteNameAndSiteDerivedFromPath : SPSearchDatabaseAction
{
	public override string Description => "Make sitename an alias of site";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474454u, string.Format(CultureInfo.InvariantCulture, "SiteNameAndSiteDerivedFromPath upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql("\r\n  update dbo.mssmanagedProperties set retrievable = 1, isinfixedcolumnoptimizedresults = 1, lastmodified = CURRENT_TIMESTAMP where pid = 0x7ffeffef\r\n  update dbo.mssmanagedPropAliases set pid = 0x7ffeffef where pid = 85\r\n  delete dbo.mssSchemaPropertyMappings where pid = 85\r\n  delete dbo.mssManagedProperties where pid = 85\r\n  if not exists (select 1 from dbo.mssmanagedPropAliases where pid = 0x7ffeffef and Alias = 'SiteName')\r\n  begin\r\n     Insert dbo.mssmanagedPropAliases (pid, Alias) values(0x7ffeffef, 'SiteName')\r\n  end\r\n  update dbo.mssSchemaHighLevelProps set LastManagedProp = CURRENT_TIMESTAMP, LastManagedPropDeleted = CURRENT_TIMESTAMP");
	}
}
