using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.2.0")]
internal class UpgradeSearchTimerJobName : SPSearchServiceAction
{
	private const string O12SearchTimerJobName = "SharePoint Services Search Refresh";

	private readonly string O14SearchTimerJobName = StringResourceManager.GetInvariantCultureString(LocStringId.SPSearchService_ServerJob_Title);

	public override string Description => "Upgrade the name of the SPSearchJobDefinition";

	public override void Upgrade()
	{
		SPFarm farm = base.SearchService.Farm;
		SPSearchJobDefinition sPSearchJobDefinition = (SPSearchJobDefinition)farm.GetObject("SharePoint Services Search Refresh", base.SearchService.Id, typeof(SPSearchJobDefinition));
		if (sPSearchJobDefinition != null)
		{
			sPSearchJobDefinition.Name = O14SearchTimerJobName;
			sPSearchJobDefinition.Title = null;
			sPSearchJobDefinition.Update(ensure: true);
		}
	}
}
