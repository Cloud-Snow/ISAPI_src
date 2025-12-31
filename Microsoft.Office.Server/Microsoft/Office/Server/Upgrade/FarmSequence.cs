using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(FarmAction))]
[Guid("3A9FDACB-C088-420D-9670-043C1417F6F2")]
[Phase(0)]
[TargetSchemaVersion("14.0.2.0")]
[TargetUpgradableObject(typeof(SPFarm))]
internal class FarmSequence : SPPersistedObjectSequence
{
	internal SPFarm Farm => (SPFarm)base.UpgradableObject;

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		if (base.Session.MajorVersionUpgrade)
		{
			SharedResourceProvider12Collection sharedResourceProvider12Collection = new SharedResourceProvider12Collection(Farm);
			foreach (SharedResourceProvider12 item in sharedResourceProvider12Collection)
			{
				base.HierarchyManager.AddNextLevelObject(Farm, item);
			}
		}
		SessionStateService sessionStateService = SessionStateService.TryGetService(Farm);
		if (sessionStateService != null)
		{
			base.Log.InfoTag(2467680u, "Adding the SessionStateService to the hierarchy...");
			base.HierarchyManager.AddNextLevelObject(Farm, sessionStateService);
		}
		StateService stateService = StateService.TryGetService(Farm);
		if (stateService != null)
		{
			base.Log.InfoTag(2467681u, "Adding the StateService to the hierarchy...");
			base.HierarchyManager.AddNextLevelObject(Farm, stateService);
		}
	}
}
