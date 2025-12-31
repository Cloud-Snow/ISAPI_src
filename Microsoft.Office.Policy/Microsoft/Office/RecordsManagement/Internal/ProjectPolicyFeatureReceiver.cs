using System.Security.Permissions;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ProjectPolicyFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(816917u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureActivating: start.");
		if (!(properties.Feature.Parent is SPSite { Features: var features } sPSite))
		{
			ULS.SendTraceTag(816918u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureActivating: early return because the site is null.");
			return;
		}
		if (features != null)
		{
			if (features[DlcFeatureIds.ListPolicy] == null)
			{
				features.Add(DlcFeatureIds.ListPolicy);
				ULS.SendTraceTag(885320u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureActivating: successfully activate List Policy feature.");
			}
			else
			{
				ULS.SendTraceTag(885321u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "ProjectBasedRetention FeatureActivating: no need to activate List Policy feature since it is already on.");
			}
		}
		ProjectPolicyItemListUtility.CreateProjectPolicyItemList(sPSite);
		ULS.SendTraceTag(816919u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureActivating: successfully create the Project Policy Item List.");
		CommonUtility.AddEventHandler(sPSite.EventReceivers, ProjectRetentionWebEventReceiver.ReceiverName, typeof(ProjectRetentionWebEventReceiver), SPEventReceiverType.WebDeleted, ProjectRetentionWebEventReceiver.SequenceNumber, SPEventReceiverSynchronization.Synchronous);
		ULS.SendTraceTag(885322u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureActivating: successfully add WebDeleted Event Receiver.");
		ULS.SendTraceTag(816920u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureActivating: end.");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(816921u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureDeactivating: start.");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			ULS.SendTraceTag(816922u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureDeactivating: early return because the site is null.");
			return;
		}
		ProjectPolicyItemListUtility.RemoveProjectPolicyItemList(sPSite);
		ULS.SendTraceTag(816923u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureDeactivating: successfully remove the Project Policy Item List.");
		CommonUtility.RemoveEventHandler(sPSite.EventReceivers, ProjectRetentionWebEventReceiver.ReceiverName, SPEventReceiverType.WebDeleted);
		ULS.SendTraceTag(885323u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureDeactivating: successfully remove WebDeleted Event Receiver.");
		ULS.SendTraceTag(816924u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "ProjectBasedRetention FeatureDeactivating: end.");
	}
}
