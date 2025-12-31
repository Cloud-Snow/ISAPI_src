using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Processes expired items. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ExpirationTask
{
	private class ExpirationActionData
	{
		public XmlNode customDataAction;

		public string actionID;

		public string actionType;

		public IExpirationAction action;

		public string actionStageID;

		public ExpirationActionData(XmlNode customDataAction, string actionID, string actionType, IExpirationAction action, string actionStageID)
		{
			this.customDataAction = customDataAction;
			this.actionID = actionID;
			this.actionType = actionType;
			this.action = action;
			this.actionStageID = actionStageID;
		}

		internal ExpirationPostActions RunExpirationAction(SPListItem item, DateTime expireDate)
		{
			IExpirationActionWithPostActions expirationActionWithPostActions = action as IExpirationActionWithPostActions;
			ExpirationPostActions result = BaseExpirationAction.GetDefaultExpirationPostActions(item);
			if (expirationActionWithPostActions != null)
			{
				result = expirationActionWithPostActions.OnExpirationWithPostActions(item, customDataAction, expireDate);
			}
			else
			{
				action.OnExpiration(item, customDataAction, expireDate);
			}
			return result;
		}

		internal void AuditExpirationAction(SPList list, string itemUrl)
		{
			if (actionType == "workflow")
			{
				Utility.WriteItemCustomAuditEvent(list, itemUrl, PolicyResourceManager.Ids.AuditEvent_ProcessingExpiredItem, PolicyResourceManager.Ids.AuditSource_ExpirationPolicy, "<Expiration Action><StartWorkflow>" + actionID + "</StartWorkflow></Expiration Action>");
			}
			else
			{
				Utility.WriteItemCustomAuditEvent(list, itemUrl, PolicyResourceManager.Ids.AuditEvent_ProcessingExpiredItem, PolicyResourceManager.Ids.AuditSource_ExpirationPolicy, "<Expiration Action>" + actionID + "</Expiration Action>");
			}
		}
	}

	private ExpirationTask()
	{
	}

	/// <summary>Processes expired items.</summary>
	public static void Run()
	{
		ContentIterator ci = new ContentIterator();
		ci.ExecuteSitesProcessingDirect(delegate(SPSiteCollection sites)
		{
			SPWebApplication sPWebApplication = null;
			try
			{
				sPWebApplication = sites.WebApplication;
				int instanceHandle = ExpirationJobDefinition.PerfmonManager.PerfmonInstanceCreate(sPWebApplication.Name, sPWebApplication.Id);
				ULS.PerfmonInstanceSet(instanceHandle, PCID.DlcRecordsExpired_Total, 0L);
				ULS.PerfmonInstanceSet(instanceHandle, PCID.DlcRecordsExpiredRate_RawFraction, 0L);
				using (new SPMonitoredScope("Expiration job duration"))
				{
					ci.ProcessSites(sites, delegate(SPSite site)
					{
						Run(site, ci);
					}, delegate(SPSite site, Exception ex)
					{
						ULS.SendTraceTag(8214230u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Expiration catches an exception on site {0}, siteId {1}. The details on the exception: {2}", site.Url, site.ID, ex.ToString());
						ULSEvent.eventDlcPolExpTimerJobFailedSite_ss.Send(site.Url, ex.ToString());
						return false;
					});
				}
			}
			finally
			{
				if (sPWebApplication != null)
				{
					ExpirationJobDefinition.PerfmonManager.PerfmonInstanceClose(sPWebApplication.Id);
				}
			}
		});
	}

	internal static void RunInUnlockMode(SPSite site, ContentIterator ci)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPSite sPSite = site;
		bool flag = false;
		string url = site.Url;
		try
		{
			if (site.Archived)
			{
				site.Archived = false;
				flag = true;
				sPSite = new SPSite(site.ID);
				ULS.SendTraceTag(2486662u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "The site {0} is in archived mode. Temporarily unlock it for the Expiration timer job.", url);
			}
			Run(sPSite, ci);
		}
		finally
		{
			if (flag && sPSite != null)
			{
				try
				{
					sPSite.Archived = true;
					sPSite.Close();
					ULS.SendTraceTag(2486663u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "The Expiration timer job for site {0} is done. Lock the site back.", url);
				}
				catch (FileNotFoundException ex)
				{
					ULS.SendTraceTag(2486664u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Expiration catches a FileNotFoundException on site {0}. The site might be deleted. The details on the exception: {1}", url, ex.ToString());
				}
			}
		}
	}

	internal static void Run(SPSite site, ContentIterator ci)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		Guid siteSubscriptionId = GetSiteSubscriptionId(site);
		ULS.SendTraceTag(8214231u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Running retention policy on siteId: {0}, url: {1}.", site.ID, site.Url);
		HoldSettings holdSettings = new HoldSettings(site);
		List<HoldInfo> allHolds = holdSettings.GetAllHolds();
		bool flag = allHolds.Count > 0;
		if (flag)
		{
			bool queryBasedPreservationEnabled = holdSettings.QueryBasedPreservationEnabled;
			ULS.SendTraceTag(4338696u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; QBE={2} : There are {3} holds in the site.", siteSubscriptionId, site.ID, queryBasedPreservationEnabled, allHolds.Count);
		}
		if (!Expiration.HasExpirationPolicy(site))
		{
			ULS.SendTraceTag(8214232u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Site {0}, Url {1} doesn't have any expiration policy.", site.ID, site.Url);
			if (flag)
			{
				ULS.SendTraceTag(4338697u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}: Site is on hold but there is no preservation list.", siteSubscriptionId, site.ID);
			}
			return;
		}
		Hashtable globalPolicies = GetGlobalPolicies(site);
		ULS.SendTraceTag(8214233u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Checking expiration policy feature in siteId {0}, url {1}.", site.ID, site.Url);
		PolicyFeature feature = null;
		IPolicyFeature policyFeatureImplementation = PolicyFeature.GetPolicyFeatureImplementation(Expiration.PolicyId, out feature);
		if (feature == null || policyFeatureImplementation == null)
		{
			ULS.SendTraceTag(8214234u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "There is no expiration or policy feature in siteId {0}, url {1}.", site.ID, site.Url);
			return;
		}
		PolicyResourceCollection resourceList = feature.ResourceList;
		Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts = GetOfficialFileHosts(site);
		SPList projectPolicyItemList = GetProjectPolicyItems(site);
		int pmh = ExpirationJobDefinition.PerfmonManager.PerfmonGetInstance(site.WebApplication.Id);
		SPExecutionTimeCounter executionTimeCounter = GetExecutionTimeCounter();
		if (ci == null)
		{
			ci = new ContentIterator();
		}
		ULS.SendTraceTag(8214235u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing expiration for webs in siteId {0}, url {1}.", site.ID, site.Url);
		ci.ProcessSite(site, delegate(SPWeb web)
		{
			ProcessWeb(site, ci, web, projectPolicyItemList, holdSettings, globalPolicies, resourceList, OfficialFileHosts, pmh, executionTimeCounter);
		}, delegate(SPWeb web, Exception e)
		{
			if (e is FileNotFoundException)
			{
				ULS.SendTraceTag(2450450u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Expiration catches a FileNotFoundException on process web {0}. The web might be deleted. The details on the exception: {1}", web.Url, e.ToString());
			}
			else
			{
				ULS.SendTraceTag(8214236u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "There us exception when processing webId {0}, webUrl {1} on siteId {2}, siteUrl {3}. Exception {4}", web.ID, web.Url, site.ID, site.Url, e.ToString());
				ULSEvent.eventDlcPolExpTimerJobFailedWeb_ss.Send(web.Url, e.ToString());
			}
			return false;
		});
	}

	private static SPExecutionTimeCounter GetExecutionTimeCounter()
	{
		SPMonitoredScope current = SPMonitoredScope.Current;
		SPExecutionTimeCounter result = null;
		if (current != null)
		{
			result = current.GetMonitor<SPExecutionTimeCounter>();
		}
		return result;
	}

	private static SPList GetProjectPolicyItems(SPSite site)
	{
		SPList projectPolicyItemList = ProjectPolicyItemListUtility.GetProjectPolicyItemList(site);
		if (projectPolicyItemList != null)
		{
			ProjectPolicyItemListUtility.CloseProjectItems(site, projectPolicyItemList);
		}
		return projectPolicyItemList;
	}

	private static Dictionary<Guid, SPOfficialFileHost> GetOfficialFileHosts(SPSite site)
	{
		ICollection<SPOfficialFileHost> officialFileHosts = site.WebApplication.OfficialFileHosts;
		Dictionary<Guid, SPOfficialFileHost> dictionary = new Dictionary<Guid, SPOfficialFileHost>(officialFileHosts.Count);
		foreach (SPOfficialFileHost item in officialFileHosts)
		{
			dictionary.Add(item.UniqueId, item);
		}
		return dictionary;
	}

	private static Hashtable GetGlobalPolicies(SPSite site)
	{
		PolicyCatalog policyCatalog = new PolicyCatalog(site);
		PolicyCollection policyList = policyCatalog.PolicyList;
		Hashtable hashtable = new Hashtable();
		if (policyList != null)
		{
			foreach (Policy item in policyList)
			{
				hashtable.Add(item.Id, item);
			}
		}
		return hashtable;
	}

	private static void ProcessWeb(SPSite site, ContentIterator ci, SPWeb web, SPList projectPolicyItemList, HoldSettings holdSettings, Hashtable globalPolicies, PolicyResourceCollection resourceList, Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts, int pmh, SPExecutionTimeCounter executionTimeCounter)
	{
		if (!Expiration.HasExpirationPolicy(web))
		{
			return;
		}
		ULS.SendTraceTag(8214237u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing expiration for webId {0}, webUrl {1}, siteId {2}, siteUrl {3}", web.ID, web.Url, site.ID, site.Url);
		if (projectPolicyItemList != null && web.Properties.ContainsKey("ProjectPolicyId"))
		{
			SPListItem projectPolicyItemWithProjectWebGuid = ProjectPolicyItemListUtility.GetProjectPolicyItemWithProjectWebGuid(projectPolicyItemList, web.ID);
			if (projectPolicyItemWithProjectWebGuid == null)
			{
				string id = web.Properties["ProjectPolicyId"];
				SPContentTypeId id2 = new SPContentTypeId(id);
				SPContentType sPContentType = site.RootWeb.ContentTypes[id2];
				if (sPContentType != null)
				{
					projectPolicyItemWithProjectWebGuid = ProjectPolicyItemListUtility.AddProjectPolicyItem(projectPolicyItemList, web, sPContentType);
				}
			}
		}
		IList<HoldInfo> applicableHolds;
		bool bWebUsesQBE;
		bool timeBasedOnly;
		bool flag = holdSettings.IsOnHold(web.ServerRelativeUrl, out applicableHolds, out bWebUsesQBE, out timeBasedOnly);
		Guid siteSubscriptionId = GetSiteSubscriptionId(site);
		bool queryBasedPreservationEnabled = holdSettings.QueryBasedPreservationEnabled;
		foreach (HoldInfo item in applicableHolds)
		{
			bool flag2 = !string.IsNullOrEmpty(item.Query);
			if (item.IsHoldInitiatedWeb(web.ServerRelativeUrl))
			{
				if (item.ItemHoldPeriod == 0)
				{
					ULS.SendTraceTag(4338698u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; HoldId={3}; QBE={4}; HasQuery={5} : This is an in-place hold.", siteSubscriptionId, site.ID, web.ID, item.HoldId, queryBasedPreservationEnabled, flag2);
				}
				else
				{
					ULS.SendTraceTag(4338699u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; HoldId={3}; QBE={4}; HasQuery={5} : This is a time-based hold.", siteSubscriptionId, site.ID, web.ID, item.HoldId, queryBasedPreservationEnabled, flag2);
				}
			}
		}
		if (flag && !bWebUsesQBE && !timeBasedOnly)
		{
			ULS.SendTraceTag(95200u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Skipping retention processing for web {0} because the web is on hold and doesn't use QBE.", web.Url);
			return;
		}
		web.Lists.IncludeRootFolder = true;
		string webServerRelativeUrl = web.ServerRelativeUrl;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web, delegate
		{
			ProcessWebWithAllowUnsafeUpdates(site, ci, web, globalPolicies, resourceList, OfficialFileHosts, pmh, executionTimeCounter, webServerRelativeUrl, bWebUsesQBE);
		});
	}

	private static void ProcessWebWithAllowUnsafeUpdates(SPSite site, ContentIterator ci, SPWeb web, Hashtable globalPolicies, PolicyResourceCollection resourceList, Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts, int pmh, SPExecutionTimeCounter executionTimeCounter, string webServerRelativeUrl, bool bWebUsesQBE)
	{
		web.AllowUnsafeUpdates = true;
		ci.ProcessLists(web.Lists, delegate(SPList list)
		{
			ProcessList(site, ci, web, globalPolicies, resourceList, OfficialFileHosts, pmh, executionTimeCounter, list, webServerRelativeUrl, bWebUsesQBE);
		}, delegate(SPList list, Exception e)
		{
			ULS.SendTraceTag(8214238u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "There is an exception when processing list {0} in web {1}, webId {2}, site {3}, siteId {4}. Exception: {5}.", list.Title, web.Url, web.ID, site.Url, site.ID, e);
			ULSEvent.eventDlcPolExpTimerJobFailedList_sss.Send(list.Title, web.Url, e.ToString());
			return false;
		});
	}

	private static void ProcessList(SPSite site, ContentIterator ci, SPWeb web, Hashtable globalPolicies, PolicyResourceCollection resourceList, Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts, int pmh, SPExecutionTimeCounter executionTimeCounter, SPList list, string webServerRelativeUrl, bool bWebUsesQBE)
	{
		bool flag = PreservationSiteEventReceiver.IsPreservationList(list);
		Dictionary<SPContentTypeId, Policy> dictionary = new Dictionary<SPContentTypeId, Policy>(list.ContentTypes.Count);
		ListPolicySettings listPolicySettings = new ListPolicySettings(list);
		bool flag2 = ListPolicySettings.IsListPolicyFeatureEnabled(site);
		bool flag3 = (flag2 || flag) && listPolicySettings.UseListPolicy;
		bool prepareListForRecords = false;
		bool prepareListForSendTo = false;
		if (SPComplianceUtility.IsSiteLevelPolicyFlightEnabled(site) && SPListComplianceItemContainer.HasMarkedPolicy(list))
		{
			return;
		}
		if (flag3)
		{
			if (listPolicySettings.ListPolicyCount <= 0)
			{
				return;
			}
			prepareListForRecords = listPolicySettings.PrepareListForRetentionAction("Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.Record");
			prepareListForSendTo = listPolicySettings.PrepareListForRetentionAction("Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileLink");
		}
		else
		{
			ProcessListContentTypes(globalPolicies, list, ref prepareListForRecords, dictionary, ref prepareListForSendTo);
			if (dictionary.Count == 0)
			{
				return;
			}
		}
		if (prepareListForSendTo || prepareListForRecords)
		{
			Records.ConfigureListFieldsForIPRAndOverlay(list, prepareListForRecords);
		}
		Expiration.EnsureExpirationDateFieldIndexed(list);
		ProcessListItems(ci, web, resourceList, OfficialFileHosts, pmh, executionTimeCounter, list, webServerRelativeUrl, bWebUsesQBE, flag3, listPolicySettings, dictionary, flag, flag2);
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.IPPolicyClearNextExpiration, new KeyValuePair<string, string>[0]);
		if (expFeature != null && expFeature.Enabled)
		{
			listPolicySettings.ClearNextExpirationDate();
		}
		foreach (Policy value in dictionary.Values)
		{
			value.Dispose();
		}
	}

	private static void ProcessListItems(ContentIterator ci, SPWeb web, PolicyResourceCollection resourceList, Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts, int pmh, SPExecutionTimeCounter executionTimeCounter, SPList list, string webServerRelativeUrl, bool bWebUsesQBE, bool usesListPolicy, ListPolicySettings listPolicy, Dictionary<SPContentTypeId, Policy> ctPolicies, bool bIsPreservationList, bool isListPolicyFeatureEnabled)
	{
		uint uLoggedExceptions = 0u;
		bool bHoldsEnabledList = Hold.IsHoldEnabled(list);
		int capacity = (usesListPolicy ? listPolicy.ListPolicyCount : ctPolicies.Count);
		Dictionary<string, ExpirationActionData> actionCache = new Dictionary<string, ExpirationActionData>(capacity);
		string strFoldersQuery = GetStrFoldersQuery(list);
		ULS.SendTraceTag(8214239u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing expiration policy in site {0}, siteId {1}, web {2}, webId {3}, list {4}, query {5}.", web.Site.Url, web.Site.ID, web.Url, web.ID, list.Title, strFoldersQuery);
		ci.ProcessListItems(list, strFoldersQuery, fRecursive: true, delegate(SPListItemCollection items)
		{
			ProcessExpiredItems(ci, items, list, fIncludeFolderItems: true, bIsPreservationList, bHoldsEnabledList, isListPolicyFeatureEnabled, usesListPolicy, webServerRelativeUrl, listPolicy, resourceList, ctPolicies, OfficialFileHosts, actionCache, bWebUsesQBE, 10u, uLoggedExceptions, pmh, executionTimeCounter);
		}, delegate(SPListItemCollection items, Exception e)
		{
			ULSEvent.eventDlcPolExpTimerJobFailedList_sss.Send(list.Title, web.Url, e.ToString());
			return false;
		});
		string text = string.Format(CultureInfo.InvariantCulture, "<Where><Leq><FieldRef Name='{0}'/><Value Type='DateTime'><Today/></Value></Leq></Where>{1}", new object[2]
		{
			Expiration.ExpirationDateFieldInternalName,
			ContentIterator.ItemEnumerationOrderByNVPField
		});
		ULS.SendTraceTag(8214240u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Processing expiration policy in site {0}, siteId {1} web {2}, webId {3}, list {4}, query {5}.", web.Site.Url, web.Site.ID, web.Url, web.ID, list.Title, text);
		ci.ProcessListItems(list, text, fRecursive: true, delegate(SPListItemCollection items)
		{
			ProcessExpiredItems(ci, items, list, fIncludeFolderItems: false, bIsPreservationList, bHoldsEnabledList, isListPolicyFeatureEnabled, usesListPolicy, webServerRelativeUrl, listPolicy, resourceList, ctPolicies, OfficialFileHosts, actionCache, bWebUsesQBE, 10u, uLoggedExceptions, pmh, executionTimeCounter);
		}, delegate(SPListItemCollection items, Exception e)
		{
			ULSEvent.eventDlcPolExpTimerJobFailedList_sss.Send(list.Title, web.Url, e.ToString());
			return false;
		});
	}

	private static string GetStrFoldersQuery(SPList list)
	{
		if (ContentIterator.UseLargeListQuerySemantics(list))
		{
			return string.Format(CultureInfo.InvariantCulture, "<Where><Leq><FieldRef Name='{0}'/><Value Type='DateTime'><Today/></Value></Leq></Where>{1}", new object[2]
			{
				Expiration.ExpirationDateFieldInternalName,
				ContentIterator.ItemEnumerationOrderByNVPField
			});
		}
		return string.Format(CultureInfo.InvariantCulture, "<Where><And><Eq><FieldRef Name='FSObjType'/><Value Type='Integer'>1</Value></Eq><Leq><FieldRef Name='{0}'/><Value Type='DateTime'><Today/></Value></Leq></And></Where>{1}", new object[2]
		{
			Expiration.ExpirationDateFieldInternalName,
			ContentIterator.ItemEnumerationOrderByID
		});
	}

	private static void ProcessListContentTypes(Hashtable globalPolicies, SPList list, ref bool prepareListForRecords, Dictionary<SPContentTypeId, Policy> ctPolicies, ref bool prepareListForSendTo)
	{
		foreach (SPContentType contentType in list.ContentTypes)
		{
			Policy policy = Policy.GetPolicy(contentType, overwriteStaleSiteCollectionPolicy: false);
			if (policy == null)
			{
				continue;
			}
			if (!policy.IsLocal)
			{
				string id = policy.Id;
				if (!globalPolicies.ContainsKey(id))
				{
					continue;
				}
				Policy policy2 = (Policy)globalPolicies[id];
				PolicyDirtyItemCollection policyDirtyItemCollection = new PolicyDirtyItemCollection(policy2);
				if (policyDirtyItemCollection.Init(bCreateIfEmpty: false) && policyDirtyItemCollection.Count > 0)
				{
					continue;
				}
			}
			PolicyItem policyItem = policy.Items[Expiration.PolicyId];
			if (policyItem == null || string.IsNullOrEmpty(policyItem.CustomData))
			{
				policy.Dispose();
				continue;
			}
			prepareListForRecords |= Expiration.PrepareListForRetentionAction(policyItem.CustomData, "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.Record");
			prepareListForSendTo |= Expiration.PrepareListForRetentionAction(policyItem.CustomData, "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileLink");
			ctPolicies[contentType.Id] = policy;
		}
	}

	private static void ProcessExpiredItems(ContentIterator ci, SPListItemCollection items, SPList list, bool fIncludeFolderItems, bool bIsPreservationList, bool bHoldsEnabledList, bool bIsListPolicyFeatureEnabled, bool bUsesListPolicy, string webServerRelativeUrl, ListPolicySettings listPolicy, PolicyResourceCollection resourceList, Dictionary<SPContentTypeId, Policy> ctPolicies, Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts, Dictionary<string, ExpirationActionData> actionCache, bool bWebUsesQBE, uint uMaxLoggedExceptions, uint uLoggedExceptions, int pmh, SPExecutionTimeCounter executionTimeCounter)
	{
		bool bIsDocLib = list.BaseType == SPBaseType.DocumentLibrary;
		SPWeb web = list.ParentWeb;
		string webUrl = web.Url;
		SPSite site = web.Site;
		Guid siteSubscriptionId = GetSiteSubscriptionId(site);
		string contentDatabaseName = site.ContentDatabase.Name;
		string siteId = site.ID.ToString();
		string webId = web.ID.ToString();
		SPList preservationList = null;
		ULS.SendTraceTag(8214241u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Process expriation {0} items in list {1}, web {2}, webId {3}, site {4}, siteId {5}.", items.Count, list.Title, webUrl, web.ID, site.Url, site.ID);
		bool bUpdateItemExpirationDate = bIsListPolicyFeatureEnabled == ListPolicySettings.GetSavedListPolicyFeatureStatus(site) && listPolicy.ListPolicySystemSetting == listPolicy.UseListPolicy;
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper(fIncludeFolderItems ? "RetentionTask.ProcessExpiredItems(item)" : "RetentionTask.ProcessExpiredItems(item)", 100);
		ci.ProcessItems(items, fIncludeFolderItems, fIterateInReverseOrder: false, monitoredScopeWrapper, delegate(SPListItem item)
		{
			string text = SPUrlUtility.CombineUrl(webServerRelativeUrl, item.Url);
			if (fIncludeFolderItems == (item.FileSystemObjectType == SPFileSystemObjectType.Folder))
			{
				bool flag = Policy.IsItemExempt(item);
				if (!flag && bHoldsEnabledList)
				{
					flag = Hold.IsItemOnHold(item) || (fIncludeFolderItems && Hold.CheckForItemsOnHold(list, item.Folder));
				}
				if (flag)
				{
					ULS.SendTraceTag(1633775924u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1} because it is exempt from policy or on hold.", text, webUrl);
				}
				else
				{
					if (bWebUsesQBE && !bIsPreservationList)
					{
						if (!PreservationSiteEventReceiver.IsItemEligibleForPreservation(item))
						{
							ULS.SendTraceTag(124888u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1} because it is not eligble to particpate in query based preservation.", text, webUrl);
							return;
						}
						ULS.SendTraceTag(124889u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; ContentDB={3}: Preserving a copy of item {4} before retention processing.", siteSubscriptionId, siteId, webId, contentDatabaseName, text);
						if (preservationList == null)
						{
							preservationList = PreservationSiteEventReceiver.EnsurePreservationList(web);
						}
						PreservationSiteEventReceiver.CopyToPreservationList(text, item, preservationList);
					}
					string retentionPolicy = string.Empty;
					ScheduleType scheduleForItem = Expiration.GetScheduleForItem(item);
					object obj = item.Properties["_dlc_policyId"];
					if (bUsesListPolicy)
					{
						string uniquePolicyParentUrl = listPolicy.GetUniquePolicyParentUrl(text, out retentionPolicy);
						if (Expiration.RetentionSourceChanged(item, uniquePolicyParentUrl))
						{
							ULS.SendTraceTag(8214242u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1}, webId {2} because its policy is not updated.", text, webUrl, web.ID);
							return;
						}
						if (string.IsNullOrEmpty(uniquePolicyParentUrl) || string.IsNullOrEmpty(retentionPolicy) || ListPolicySettings.ExemptFromPolicy(retentionPolicy, scheduleForItem))
						{
							ULS.SendTraceTag(1633775925u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1}, webId {2} because its location is exempt from policy.", text, webUrl, web.ID);
							return;
						}
					}
					else
					{
						SPContentType contentType = item.ContentType;
						if (!ctPolicies.TryGetValue(contentType.Id, out var value))
						{
							ULS.SendTraceTag(1633775926u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1} because its content type {2} does not have a policy.", text, webUrl, contentType.Name);
							return;
						}
						PolicyItem policyItem = value?.Items[Expiration.PolicyId];
						if (policyItem != null && Expiration.RetentionSourceChanged(item, policyItem.StaticId))
						{
							ULS.SendTraceTag(8214243u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1}, webId {2} because its policy is not updated.", text, webUrl, web.ID);
							return;
						}
						retentionPolicy = ((policyItem == null) ? string.Empty : policyItem.CustomData);
					}
					using (EventReceiverUtility.GetDisabledEventFiringScope("Retention processing for: " + text))
					{
						XmlNode customDataFormula = null;
						string itemStageXml = string.Empty;
						DateTime? expirationDateForItem = Expiration.GetExpirationDateForItem(item, retentionPolicy, bCachedFormula: false, out itemStageXml, out customDataFormula);
						if (!expirationDateForItem.HasValue || expirationDateForItem > DateTime.Now || string.IsNullOrEmpty(itemStageXml))
						{
							ULS.SendTraceTag(1633775927u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Skipping retention processing for item {0} on web {1} because there is an unprocessed schedule update.", text, webUrl);
							if (bUpdateItemExpirationDate)
							{
								item.Properties[Expiration.ItemRetentionFormulaProperty] = ((customDataFormula != null) ? customDataFormula.OuterXml : string.Empty);
								Expiration.SetExpirationDateForItem(item, expirationDateForItem, bUpdate: true, bUpdateCanFail: true);
							}
							return;
						}
						ExpirationActionData value2 = null;
						if (!actionCache.TryGetValue(itemStageXml, out value2))
						{
							value2 = ParseExpirationAction(itemStageXml, resourceList, OfficialFileHosts, bIsDocLib);
							actionCache[itemStageXml] = value2;
						}
						if (value2 == null)
						{
							ULS.SendTraceTag(1633775928u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Skipping retention processing for item {0} on web {1} because the expiration action could not be retrieved for schedule: {2}", text, webUrl, itemStageXml);
							return;
						}
						ULS.SendTraceTag(1633775929u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; ContentDB={3}: Processing retention for item {4}: {5}", siteSubscriptionId, siteId, webId, contentDatabaseName, text, itemStageXml);
						int iD = item.ID;
						ExpirationPostActions expirationPostActions = value2.RunExpirationAction(item, expirationDateForItem.Value);
						if ((expirationPostActions & ExpirationPostActions.RefreshItem) == ExpirationPostActions.RefreshItem)
						{
							try
							{
								item = list.GetItemById(iD);
								text = SPUrlUtility.CombineUrl(webServerRelativeUrl, item.Url);
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(858863977u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "File {0} could not be retrieved. Exception: {1}", text, ex.Message);
								expirationPostActions = ExpirationPostActions.None;
							}
						}
						ULS.SendTraceTag(1633776176u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; ContentDB={3}: Processing retention post actions for item {4}:{5}", siteSubscriptionId, siteId, webId, contentDatabaseName, text, expirationPostActions.ToString());
						if (expirationPostActions != ExpirationPostActions.None && item != null)
						{
							if ((expirationPostActions & ExpirationPostActions.SkipSite) == ExpirationPostActions.SkipSite)
							{
								ci.Cancel = true;
								return;
							}
							SPFile sPFile = null;
							bool flag2 = false;
							if ((expirationPostActions & ExpirationPostActions.UndoCheckOutBeforeUpdate) == ExpirationPostActions.UndoCheckOutBeforeUpdate)
							{
								sPFile = item.File;
								if (Utility.IsFileCheckedOutByUser(sPFile, web.CurrentUser.Sid))
								{
									sPFile.UndoCheckOut();
									flag2 = true;
								}
							}
							DateTime? dateTime = null;
							item.Properties["_dlc_LastRun"] = DateTime.Now.ToString(DateTimeFormatInfo.InvariantInfo);
							if (obj != null)
							{
								item.Properties["_dlc_policyId"] = obj.ToString();
							}
							if ((expirationPostActions & ExpirationPostActions.RecalcExpirationDate) == ExpirationPostActions.RecalcExpirationDate)
							{
								item[Expiration.ExpirationDateFieldInternalName] = null;
								if (!string.IsNullOrEmpty(value2.actionStageID))
								{
									item.Properties["_dlc_ItemStageId"] = value2.actionStageID;
									dateTime = Expiration.GetExpirationDateForItem(item, retentionPolicy, bCachedFormula: false, out itemStageXml, out customDataFormula);
									item.Properties[Expiration.ItemRetentionFormulaProperty] = ((customDataFormula != null) ? customDataFormula.OuterXml : string.Empty);
									if (dateTime.HasValue)
									{
										item[Expiration.ExpirationDateFieldInternalName] = dateTime.Value;
									}
								}
							}
							if ((expirationPostActions & ExpirationPostActions.ExemptFromPolicy) == ExpirationPostActions.ExemptFromPolicy)
							{
								item[Policy.ExemptFieldInternalName] = true;
							}
							if ((expirationPostActions & ExpirationPostActions.Update) == ExpirationPostActions.Update)
							{
								item.SystemUpdate();
							}
							if ((expirationPostActions & ExpirationPostActions.Audit) == ExpirationPostActions.Audit)
							{
								value2.AuditExpirationAction(list, text);
							}
							if ((expirationPostActions & ExpirationPostActions.Recycle) == ExpirationPostActions.Recycle || (expirationPostActions & ExpirationPostActions.Delete) == ExpirationPostActions.Delete)
							{
								ULS.SendTraceTag(4338700u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; ContentDB={3}: Processing delete/recycle action for item {4}", siteSubscriptionId, siteId, webId, contentDatabaseName, text);
								sPFile = web.GetFile(text);
								if (item.FileSystemObjectType != SPFileSystemObjectType.File)
								{
									item = list.GetItemById(iD);
								}
								else if (sPFile != null && sPFile.CheckOutType != SPFile.SPCheckOutType.None)
								{
									sPFile.UndoCheckOut();
									item = sPFile.Item;
								}
								if ((expirationPostActions & ExpirationPostActions.Recycle) == ExpirationPostActions.Recycle)
								{
									if (sPFile != null)
									{
										sPFile.Recycle();
									}
									else
									{
										item.Recycle();
									}
								}
								else if ((expirationPostActions & ExpirationPostActions.Delete) == ExpirationPostActions.Delete)
								{
									if (sPFile != null)
									{
										sPFile.Delete();
									}
									else
									{
										item.Delete();
									}
								}
								ULS.SendTraceTag(4338701u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; ContentDB={3}: Successfully processed delete/recycle action for item {4}", siteSubscriptionId, siteId, webId, contentDatabaseName, text);
							}
							else if (flag2 && (expirationPostActions & ExpirationPostActions.KeepCheckedOutToSystem) == ExpirationPostActions.KeepCheckedOutToSystem && sPFile != null && sPFile.CheckOutType == SPFile.SPCheckOutType.None)
							{
								sPFile.CheckOut();
							}
						}
						ULS.SendTraceTag(4035521u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SiteSubscriptionId={0}; SiteId={1}; WebId={2}; ContentDB={3}: Successfully processed expiration for item {4}:{5}", siteSubscriptionId, siteId, webId, contentDatabaseName, text, expirationPostActions.ToString());
					}
					if (executionTimeCounter != null)
					{
						ULS.PerfmonInstanceIncrement(pmh, PCID.DlcRecordsExpired_Total, 1L);
						ULS.PerfmonInstanceIncrement(pmh, PCID.DlcRecordsExpiredRate_RawFraction, 1L);
						ULS.PerfmonInstanceSet(pmh, PCID.DlcRecordsExpiredRate_RawFractionBase, (long)(executionTimeCounter.ElapsedTime.TotalSeconds * 100.0));
					}
				}
			}
		}, delegate(SPListItem item, Exception e)
		{
			ULS.SendTraceTag(8214272u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Fail to process item {0}, list {1}, web {2}, webId {3}, site {4}, siteId {5}. Exception: {6}.", item.Url, list.Title, web.Url, web.ID, site.Url, site.ID, e);
			if (uLoggedExceptions < uMaxLoggedExceptions)
			{
				ULSEvent.eventDlcPolExpActFailedItem_ss.Send(web.Url + "/" + item.Url, e.ToString());
				uLoggedExceptions++;
			}
			return false;
		});
	}

	internal static Guid GetSiteSubscriptionId(SPSite site)
	{
		Guid result = Guid.Empty;
		if (site.SiteSubscription != null && site.SiteSubscription.Id != null)
		{
			result = site.SiteSubscription.Id.Id;
		}
		return result;
	}

	private static ExpirationActionData ParseExpirationAction(string retentionXml, PolicyResourceCollection resourceList, Dictionary<Guid, SPOfficialFileHost> OfficialFileHosts, bool bIsDocLib)
	{
		if (string.IsNullOrEmpty(retentionXml))
		{
			return null;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(retentionXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNode xmlNode = xmlDocument.SelectSingleNode("data");
		XmlAttribute xmlAttribute = xmlNode.Attributes["stageId"];
		string actionStageID = ((xmlAttribute != null) ? xmlAttribute.Value : string.Empty);
		XmlNode xmlNode2 = xmlDocument.SelectSingleNode("data" + "/" + "action");
		string value = xmlNode2.Attributes["id"].Value;
		string value2 = xmlNode2.Attributes["type"].Value;
		IExpirationAction expirationAction = null;
		if (value2 == "workflow")
		{
			expirationAction = new WorkflowExpirationAction(value);
		}
		else
		{
			switch (value)
			{
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.Delete":
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.MoveToRecycleBin":
				expirationAction = new DeleteItemExpirationAction(value == "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.MoveToRecycleBin");
				break;
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileCopy":
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileMove":
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileLink":
			{
				if (!bIsDocLib)
				{
					break;
				}
				XmlAttribute xmlAttribute2 = xmlNode2.Attributes["destnId"];
				XmlAttribute xmlAttribute3 = xmlNode2.Attributes["destnName"];
				XmlAttribute xmlAttribute4 = xmlNode2.Attributes["destnUrl"];
				string text = ((xmlAttribute2 == null) ? string.Empty : xmlAttribute2.Value);
				Guid key = (string.IsNullOrEmpty(text) ? Guid.Empty : new Guid(text));
				SPOfficialFileHost value3 = null;
				if (!OfficialFileHosts.TryGetValue(key, out value3))
				{
					value3 = new SPOfficialFileHost();
					value3.OfficialFileName = xmlAttribute3.Value;
					value3.OfficialFileUrl = new Uri(xmlAttribute4.Value);
				}
				if (value3 != null)
				{
					XmlAttribute xmlAttribute5 = xmlNode2.Attributes["destnExplanation"];
					string text2 = ((xmlAttribute5 == null) ? string.Empty : xmlAttribute5.Value);
					SPOfficialFileHost sPOfficialFileHost = new SPOfficialFileHost(bCreateUniqueId: false);
					sPOfficialFileHost.CopyFrom(value3);
					if (!string.IsNullOrEmpty(text2))
					{
						sPOfficialFileHost.Explanation = text2;
					}
					sPOfficialFileHost.Action = ((!value.Equals("Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileCopy")) ? (value.Equals("Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.SubmitFileMove") ? SPOfficialFileAction.Move : SPOfficialFileAction.Link) : SPOfficialFileAction.Copy);
					expirationAction = new SubmitFileExpirationAction(sPOfficialFileHost);
				}
				break;
			}
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.DeleteProject":
				expirationAction = new DeleteProjectExpirationAction();
				break;
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.EmailNotificationOnProjectDeletion":
				expirationAction = new EmailNotificationOnProjectDeletionExpirationAction();
				break;
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.Skip":
				expirationAction = new SkipStageExpirationAction();
				break;
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.Record":
				expirationAction = new MakeRecordExpirationAction();
				break;
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.DeletePreviousDrafts":
				expirationAction = new DeletePreviousDraftsExpirationAction();
				break;
			case "Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.DeletePreviousVersions":
				expirationAction = new DeletePreviousVersionsExpirationAction();
				break;
			case "Microsoft.Office.RecordsManagement.RecordsRepository.RecordsRepositoryExpirationAction":
				expirationAction = new RecordsRepositoryExpirationAction();
				break;
			default:
			{
				PolicyResource policyResource = resourceList[value];
				if (policyResource == null)
				{
					ULSEvent.eventDlcPolExpActCustomNA_s.Send(value);
					break;
				}
				try
				{
					expirationAction = Utility.CreateInstanceOfType<IExpirationAction>(policyResource.AssemblyName, policyResource.ClassName, fThrowOnError: true, fCacheInstances: false);
				}
				catch (Exception ex)
				{
					ULSEvent.eventDlcPolExpActCustomLoadFailed_ss.Send(policyResource.Id, ex.ToString());
				}
				break;
			}
			}
		}
		if (expirationAction != null)
		{
			return new ExpirationActionData(xmlNode2, value, value2, expirationAction, actionStageID);
		}
		return null;
	}
}
