using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.227.0")]
internal class IncreaseMaxRetrievalLengthForNoteAndHtmlSiteColumns : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Increasing the MaxRetrievalLength for Note and HTML site columns";

	public override void Upgrade()
	{
		base.Log.DebugTag(2762452u, string.Format(CultureInfo.InvariantCulture, "{0} on database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("BodyOWSMTXT");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("PublishingPageContentOWSHTML");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("SBWPageContent1OWSHTML");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("WikiFieldOWSMTXT");
	}
}
