using System.Security.Permissions;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DocumentRoutingFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		SPWeb contextWeb = properties.Feature.Parent as SPWeb;
		CommonUtilities.ConfirmNotNull(contextWeb, "contextWeb");
		EcmDocumentRoutingWeb routingWeb = new EcmDocumentRoutingWeb(contextWeb);
		if (routingWeb.IsRoutingEnabled)
		{
			CultureUtility.RunWithWebCulture(contextWeb, delegate
			{
				routingWeb.RouterOwners = contextWeb.CurrentUser.LoginName;
				routingWeb.EnforceRouting = true;
				routingWeb.Update();
				SPList dropOffZone = routingWeb.DropOffZone;
				DocumentRouterProvisioner.EnsureDropOffZoneContentTypes(dropOffZone);
				dropOffZone.ForceCheckout = true;
				dropOffZone.EnableVersioning = false;
				dropOffZone.AllowDeletion = false;
				dropOffZone.NoCrawl = true;
				dropOffZone.Update();
				SPList routingRuleList = routingWeb.RoutingRuleList;
				DocumentRouterProvisioner.EnsureRoutingListContentTypes(routingRuleList);
				DocumentRouterProvisioner.UpdateRouterFieldOnList(routingRuleList);
				DocumentRouterProvisioner.EnsureRoutingListViews(routingRuleList);
				routingRuleList.Hidden = true;
				routingRuleList.AllowDeletion = false;
				routingRuleList.DisableGridEditing = true;
				if (!routingRuleList.HasUniqueRoleAssignments)
				{
					if (contextWeb.AssociatedOwnerGroup == null && contextWeb.HasUniqueRoleAssignments)
					{
						contextWeb.CreateDefaultAssociatedGroups(null, null, contextWeb.Title);
					}
					routingRuleList.BreakRoleInheritance(copyRoleAssignments: false);
					routingRuleList.AnonymousPermMask64 = SPBasePermissions.EmptyMask;
					if (contextWeb.AssociatedOwnerGroup != null)
					{
						SPRoleDefinition byType = contextWeb.RoleDefinitions.GetByType(SPRoleType.Administrator);
						SPRoleAssignment roleAssignment = new SPRoleAssignment(contextWeb.AssociatedOwnerGroup)
						{
							RoleDefinitionBindings = { byType }
						};
						routingRuleList.RoleAssignments.Add(roleAssignment);
					}
				}
				routingRuleList.Update();
				DocumentRouterProvisioner.EnsureSetupOFUGroup(contextWeb);
				MetadataNavigationFeatureReceiver.CommonActivateForRouting(contextWeb, bDeferUpdate: false);
			});
		}
		else
		{
			ULS.SendTraceTag(2004449385u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Routing Engine: Couldn't update routing in web, routing is not enabled in SPWeb {0}", contextWeb.Url);
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		CommonUtilities.ConfirmNotNull(sPWeb, "contextWeb");
		EcmDocumentRoutingWeb ecmDocumentRoutingWeb = new EcmDocumentRoutingWeb(sPWeb);
		ecmDocumentRoutingWeb.EnforceRouting = false;
		ecmDocumentRoutingWeb.Update();
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}
