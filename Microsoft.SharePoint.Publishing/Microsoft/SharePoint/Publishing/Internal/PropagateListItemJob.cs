using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Publishing.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class PropagateListItemJob : SPWorkItemJobDefinition
{
	private WorkItemTimerJobState timerJobState;

	internal static string DefaultTimerJobName => "VariationsPropagateListItem";

	public override string Description => Resources.GetString("PropagateListItemJobDefinitionDescription");

	internal static Guid PropagateListItemWorkItemGuid => new Guid("0B1B30B6-688A-4008-8ADE-A9736972B5E1");

	public override string DisplayName => Resources.GetString("PropagateListItemJobDefinitionName");

	public override bool EnableBackup => true;

	public PropagateListItemJob()
	{
	}

	public PropagateListItemJob(SPWebApplication webApp)
		: base(DefaultTimerJobName, webApp)
	{
	}

	public override Guid WorkItemType()
	{
		return PropagateListItemWorkItemGuid;
	}

	private void ProcessWorkItemCore(SPWorkItem workItem, WorkItemTimerJobState timrJobState)
	{
		CommonUtilities.ConfirmNotNull(workItem, "workItem");
		ULS.SendTraceTag(1406732u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Entering ProcessWorkItem for class '{0}' .", GetType().ToString());
		PropagateListItemWorkItem propagateListItemWorkItem = PropagateListItemWorkItem.Deserialize(workItem.TextPayload);
		CommonUtilities.ConfirmNotNull(propagateListItemWorkItem, "PropagateListItemWorkItem");
		checked
		{
			using (SPSite sPSite = new SPSite(workItem.SiteId))
			{
				using SPWeb rootWeb = sPSite.RootWeb;
				CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite, forceRefresh: true);
				using SPWeb variationRootWeb = sPSite.OpenWeb(CommonUtilities.GetSiteRelativeUrlFromFullUrl(cachedVariationSettings.RootPublishingWebUrl), requireExactUrl: false);
				using (new ThreadCultureScope(cachedVariationSettings.RootWebLocale, cachedVariationSettings.RootWebUICulture))
				{
					using SPWeb sPWeb = sPSite.OpenWeb(workItem.WebId);
					using (new VariationContext(sPSite, rootWeb, variationRootWeb))
					{
						IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("PropagateListItemJobTitle"), LongRunningOperationJob.OperationType.VariationCreatePage, sPWeb);
						List<VariationCreateUpdateError> errors = new List<VariationCreateUpdateError>();
						try
						{
							SPList sPList = sPWeb.Lists[propagateListItemWorkItem.listId];
							MultiLingualResourceList multiLingualResourceList = new MultiLingualResourceList(sPList);
							variationsLog.AddSuccess(Resources.GetFormattedString("PropagateListItemJobStartMessage", sPList.RootFolder.Url));
							List<SPListItem> list = new List<SPListItem>();
							foreach (Guid itemId in propagateListItemWorkItem.itemIds)
							{
								SPListItem itemByUniqueId = sPList.GetItemByUniqueId(itemId);
								list.Add(itemByUniqueId);
							}
							PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
							foreach (VariationLabel spawnedLabel in cachedVariationSettings.SpawnedLabels)
							{
								if (spawnedLabel.IsSource)
								{
									ULS.SendTraceTag(2187414u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "PropagateListItemJob: label {0} is a source continuing to next label.", spawnedLabel.Title);
									continue;
								}
								PublishingWeb variation = publishingWeb.GetVariation(spawnedLabel);
								SPList variation2 = multiLingualResourceList.GetVariation(variation, spawnedLabel);
								if (variation2 == null)
								{
									ULS.SendTraceTag(2187415u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "PropagateListItemJob: Unable to get target list for label {0}.  Continuing for next label.", spawnedLabel.Title);
									continue;
								}
								MultiLingualResourceList multiLingualResourceList2 = new MultiLingualResourceList(variation2);
								if (!multiLingualResourceList2.IsReceivingUpdates)
								{
									ULS.SendTraceTag(2187416u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "PropagateListItemJob: Label {0} is set to manually receive updates.  Continuing for next label.", spawnedLabel.Title);
									continue;
								}
								List<SPListItem> list2 = new List<SPListItem>();
								List<SPListItem> list3 = new List<SPListItem>();
								foreach (SPListItem item in list)
								{
									if (MultiLingualResourceList.GetPeerItemId(item, variation2).Equals(Guid.Empty))
									{
										list3.Add(item);
									}
									else
									{
										list2.Add(item);
									}
								}
								ULS.SendTraceTag(2187417u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "PropagateListItemJob: Determined label {0} has {1} new items and {2} updated items", spawnedLabel.Title, list3.Count, list2.Count);
								DeploymentWrapper deploymentWrapper = new DeploymentWrapper(sPSite, multiLingualResourceList.List);
								if (list3.Count > 0)
								{
									CamlQueryHelper camlQueryHelper = new CamlQueryHelper();
									for (int i = 0; i < list3.Count; i++)
									{
										camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "UniqueId", SPFieldType.Guid, list3[i].UniqueId.ToString());
										if (i > 0)
										{
											camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Or);
										}
									}
									SPQuery query = camlQueryHelper.Query;
									query.RowLimit = (uint)list2.Count;
									query.ViewAttributes = "Scope=\"RecursiveAll\"";
									SPListItemCollection items = sPList.GetItems(query);
									deploymentWrapper.CreateVariantItems(publishingWeb, variation, multiLingualResourceList.List, variation2, items, enforceMajorVersion: false, cachedVariationSettings, spawnedLabel, null, null, variationsLog, errors);
								}
								if (list2.Count <= 0)
								{
									continue;
								}
								foreach (SPListItem item2 in list2)
								{
									deploymentWrapper.SynchronizePeerItems(item2, variation2, cachedVariationSettings, variationsLog, errors);
								}
							}
						}
						finally
						{
							variationsLog.LogErrors(errors);
							variationsLog.CloseSiteAndWeb();
						}
					}
				}
			}
			ULS.SendTraceTag(2187418u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "End ProcessWorkItem for class PropagateListItemJob::ProcessWorkItemCore");
		}
	}

	public override void Execute(SPJobState jobState)
	{
		timerJobState = new WorkItemTimerJobState(fetchWeb: true);
		try
		{
			base.Execute(jobState);
		}
		finally
		{
			timerJobState.Dispose();
			timerJobState = null;
		}
	}

	protected override bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		TimerJobUtility timerJobUtility = new TimerJobUtility("Variations propagate list item job", jobState);
		timerJobState.OnNextWorkItem(workItem);
		return timerJobUtility.ProcessWorkItem(workItems, workItem, timerJobState, ProcessWorkItemCore);
	}
}
