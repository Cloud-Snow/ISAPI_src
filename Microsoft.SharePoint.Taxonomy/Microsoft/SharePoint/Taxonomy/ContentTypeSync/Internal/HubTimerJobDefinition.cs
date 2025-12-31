using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

[Guid("D7C885BB-6145-4484-88F1-B6268D00F437")]
internal class HubTimerJobDefinition : SPFirstAvailableServiceJobDefinition
{
	private const string LastHubUri = "LastContentTypeHubUri";

	private const int NumberOfProgressUpdates = 20;

	public override bool EnableBackup => true;

	public override string DisplayName => Resources.GetString("HubTimerJobTitle");

	public override string Description => Resources.GetString("DescriptionHubTimerJob");

	public HubTimerJobDefinition()
	{
	}

	internal HubTimerJobDefinition(string name, SPService service)
		: base(name, service)
	{
	}

	public override void Execute(SPJobState jobState)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("HubTimerJobDefinition.Execute", TaggingUtilities.ReserveTag(7693020u), TaggingUtilities.ReserveTag(7693021u), TaggingUtilities.ReserveTag(7693022u));
		if (jobState == null)
		{
			throw new ArgumentNullException("jobState");
		}
		ULS.SendTraceTag(947482933u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Metadata Hub timer job starts.");
		Dictionary<Uri, List<MetadataWebServiceApplicationProxy>> dictionary = new Dictionary<Uri, List<MetadataWebServiceApplicationProxy>>();
		foreach (MetadataWebServiceApplicationProxy proxy in MetadataWebServiceApplicationProxy.GetProxies())
		{
			if (proxy.Status != SPObjectStatus.Online)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7693023u), string.Format(CultureInfo.InvariantCulture, "Skipped proxy {0} because it is not online", new object[1] { proxy.Id.ToString() }));
				continue;
			}
			try
			{
				if (!proxy.GetIsServiceApplicationPartitioned())
				{
					PopulateMap(proxy, null, dictionary);
					continue;
				}
				foreach (SPSiteSubscription siteSubscription in SPFarm.Local.SiteSubscriptions)
				{
					PopulateMap(proxy, siteSubscription, dictionary);
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7693024u), string.Format(CultureInfo.InvariantCulture, "Proxy {0} throws an exception: {1}", new object[2]
				{
					proxy.Name,
					ex.ToString()
				}));
			}
		}
		string text = jobState["LastContentTypeHubUri"] as string;
		SortedList<string, Uri> sortedList = new SortedList<string, Uri>();
		foreach (Uri key in dictionary.Keys)
		{
			sortedList.Add(key.ToString(), key);
		}
		int num = dictionary.Keys.Count / 20;
		if (num == 0)
		{
			num = 1;
		}
		bool flag = !string.IsNullOrEmpty(text);
		int num2 = 0;
		foreach (KeyValuePair<string, Uri> item in sortedList)
		{
			if (jobState.ShouldStop)
			{
				return;
			}
			if (!flag || sortedList.Comparer.Compare(item.Key, text) > 0)
			{
				ProcessHubSite(item.Value, dictionary[item.Value]);
				jobState["LastContentTypeHubUri"] = item.Key;
			}
			num2 = checked(num2 + 1);
			if (num2 % num == 0)
			{
				float num3 = (float)num2 / (float)dictionary.Keys.Count * 100f;
				UpdateProgress(checked((int)num3));
			}
		}
		if (num2 % num != 0)
		{
			UpdateProgress(100);
		}
		ULS.SendTraceTag(947482934u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Metadata Hub timer job ends.");
		sPReliabilityMonitor.Success();
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation info)
	{
		CommonUtilities.ConfirmNotNull(info, "info");
		MetadataWebService value = SPFarm.Local.Services.GetValue<MetadataWebService>();
		if (value == null)
		{
			info.Log(SPBackupRestoreLogSeverity.Warning, Resources.GetString("ErrorMetadataServiceNotInstalled"));
		}
		else
		{
			SPJobDefinition sPJobDefinition = null;
			foreach (SPJobDefinition jobDefinition in value.JobDefinitions)
			{
				if (jobDefinition.Name.Equals(base.Name))
				{
					sPJobDefinition = jobDefinition;
					break;
				}
			}
			try
			{
				if (sPJobDefinition != null)
				{
					info.Log(SPBackupRestoreLogSeverity.Verbose, Resources.GetString("RestoreJobDefinitionUpdatingLiveObject"));
					sPJobDefinition.Schedule = base.Schedule;
					sPJobDefinition.IsDisabled = base.IsDisabled;
					sPJobDefinition.Retry = base.Retry;
					sPJobDefinition.Update();
				}
				else
				{
					info.Log(SPBackupRestoreLogSeverity.Verbose, Resources.GetString("RestoreJobDefinitionUpdatingRestoredObject"));
					info.ChangePersistedObjectParentId(value.Id);
					Update(ensure: true);
				}
			}
			catch (Exception ex)
			{
				info.Log(SPBackupRestoreLogSeverity.Warning, ex.Message);
				ULS.SendTraceTag(1701262441u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Hub timer job restore failed: {0}", ex.StackTrace);
			}
		}
		info.CurrentProgress = 100;
		return true;
	}

	private static void PopulateMap(MetadataWebServiceApplicationProxy proxy, SPSiteSubscription siteSubscription, Dictionary<Uri, List<MetadataWebServiceApplicationProxy>> map)
	{
		Uri uri = null;
		Guid rawPartitionId = proxy.GetRawPartitionId(siteSubscription);
		uri = proxy.GetContentTypeSyndicationHub(rawPartitionId);
		if (uri != null)
		{
			List<MetadataWebServiceApplicationProxy> list = null;
			list = (map.ContainsKey(uri) ? map[uri] : (map[uri] = new List<MetadataWebServiceApplicationProxy>()));
			if (!list.Contains(proxy))
			{
				list.Add(proxy);
			}
		}
	}

	private static void ProcessHubSite(Uri hubSiteUrl, List<MetadataWebServiceApplicationProxy> proxyList)
	{
		SPSite sPSite = null;
		string text = hubSiteUrl.ToString();
		ULS.SendTraceTag(1630562104u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Processing hub site {0}", text);
		try
		{
			using (sPSite = new SPSite(text))
			{
				if (sPSite.Features[FeatureIds.MetadataHub] == null)
				{
					ULS.SendTraceTag(947482936u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "The site {0} does not have hub feature enabled. Skip it.", text);
				}
				else
				{
					TaxonomySession session = new TaxonomySession(sPSite);
					SPWeb rootWeb = sPSite.RootWeb;
					SPChangeToken previousChangeToken = GetPreviousChangeToken(rootWeb);
					SPChangeToken currentChangeToken = rootWeb.CurrentChangeToken;
					if (previousChangeToken != currentChangeToken && currentChangeToken != null)
					{
						ProcessChanges(rootWeb, previousChangeToken, currentChangeToken);
						rootWeb.Properties["MetadataHubPreviousToken"] = currentChangeToken.ToString();
						rootWeb.Properties.Update();
					}
					else if (previousChangeToken == currentChangeToken)
					{
						ULS.SendTraceTag(1127454u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Skip processing changes on the hub site {0} because of same token.", text);
					}
					else if (currentChangeToken == null)
					{
						ULS.SendTraceTag(1127455u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Skip processing changes on the hub site {0} because of CurrentChangeToken is null.", text);
					}
					SynchronizeLog(session, rootWeb, proxyList);
				}
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UpgradeContentTypeHubs))
				{
					UpgradeHubIfOnly14ModeSite(sPSite);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947482981u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to process hub site {0}: {1}", text, ex.Message);
		}
		ULS.SendTraceTag(1630562105u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Processed hub site {0}", text);
	}

	private static SPChangeToken GetPreviousChangeToken(SPWeb rootWeb)
	{
		string text = null;
		SPChangeToken result = null;
		string url = rootWeb.Url;
		if (rootWeb.Properties.ContainsKey("MetadataHubPreviousToken"))
		{
			text = rootWeb.Properties["MetadataHubPreviousToken"];
			try
			{
				if (!string.IsNullOrEmpty(text))
				{
					result = new SPChangeToken(text);
				}
			}
			catch (ArgumentException)
			{
				result = null;
				ULS.SendTraceTag(947482937u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "The previous change token {0} on the hub site '{1}' is invalid. No changes will be processed", text, url);
			}
			catch (FormatException)
			{
				result = null;
				ULS.SendTraceTag(947482977u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "The previous change token {0} on the hub site '{1}' is invalid. No changes will be processed", text, url);
			}
			catch (OverflowException)
			{
				result = null;
				ULS.SendTraceTag(947482978u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "The previous change token {0} on the hub site '{1}' is invalid. No changes will be processed", text, url);
			}
			catch (InvalidOperationException)
			{
				result = null;
				ULS.SendTraceTag(947482979u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "The previous change token {0} on the hub site '{1}' is invalid. No changes will be processed", text, url);
			}
		}
		return result;
	}

	private static int ProcessChanges(SPWeb rootWeb, SPChangeToken previousToken, SPChangeToken currentToken)
	{
		if (previousToken == null)
		{
			ULS.SendTraceTag(947482980u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Change token is missing");
		}
		SPChangeCollection changes = GetChanges(rootWeb, previousToken, currentToken);
		if (changes == null)
		{
			changes = GetChanges(rootWeb, null, currentToken);
		}
		int num = 0;
		if (changes != null)
		{
			num = changes.Count;
			if (num > 0)
			{
				ProcessChangeCollection(rootWeb, changes);
			}
		}
		else
		{
			ULS.SendTraceTag(1127457u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Cannot get changes from the hub site {0}", rootWeb.Url);
		}
		return num;
	}

	private static SPChangeCollection GetChanges(SPWeb rootWeb, SPChangeToken startToken, SPChangeToken endToken)
	{
		SPChangeCollection sPChangeCollection = null;
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.ChangeTokenStart = startToken;
		sPChangeQuery.ChangeTokenEnd = endToken;
		sPChangeQuery.Delete = true;
		sPChangeQuery.ContentType = true;
		try
		{
			return rootWeb.GetChanges(sPChangeQuery);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1127458u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, ex.Message);
			return null;
		}
	}

	private static void ProcessChangeCollection(SPWeb rootWeb, SPChangeCollection changes)
	{
		if (changes == null || changes.Count == 0)
		{
			return;
		}
		HubSharedContentTypeManager hubSharedContentTypeManager = new HubSharedContentTypeManager(rootWeb);
		foreach (SPChange change in changes)
		{
			if (change is SPChangeContentType contentTypeChange)
			{
				hubSharedContentTypeManager.ProcessContentTypeChange(contentTypeChange);
			}
		}
	}

	private static void SynchronizeLog(TaxonomySession session, SPWeb rootWeb, List<MetadataWebServiceApplicationProxy> proxyList)
	{
		List<Guid> list = new List<Guid>();
		DateTime dateTime = DateTime.MinValue;
		foreach (MetadataWebServiceApplicationProxy proxy in proxyList)
		{
			TermStore termStore = session.GetTermStore(proxy);
			if (termStore == null)
			{
				ULS.SendTraceTag(1647406962u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "Metadata web service application proxy {0} is not in a working state. Skip it.", proxy.Name);
				AddLogItem(rootWeb, proxy.Name, Guid.Empty, string.Empty, string.Empty, string.Empty, null, SyndicationUtility.GetReadableStatus(SyndicationStatus.LogSynchronizing), Resources.GetString("ErrorTermStoreNotFound"), DateTime.Now.ToLocalTime());
				continue;
			}
			Guid id = termStore.Id;
			string serviceApplicationName = id.ToString();
			if (list.Contains(id))
			{
				continue;
			}
			try
			{
				if (!rootWeb.Site.WebApplication.ServiceApplicationProxyGroup.Contains(proxy))
				{
					ULS.SendTraceTag(1630562147u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Skip log synchronization from proxy {0} for web {1} because they are not associated", proxy.Id.ToString(), rootWeb.Url);
					continue;
				}
				list.Add(id);
				serviceApplicationName = proxy.ServiceApplicationName;
				Guid rawPartitionId = proxy.GetRawPartitionId(rootWeb.Site);
				using (Stream input = proxy.GetApplicationLog(rawPartitionId))
				{
					XmlTextReader xmlTextReader = new XmlTextReader(input);
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					using XmlDataReader reader = new XmlDataReader(xmlTextReader);
					dateTime = ProcessLog(rootWeb, reader, proxy, id, serviceApplicationName);
				}
				if (dateTime > DateTime.MinValue)
				{
					proxy.ClearApplicationLog(rawPartitionId, dateTime);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667773817u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Hub log synchronization failed for proxy {0}. {1}", proxy.Name, ex.ToString());
				AddLogItem(rootWeb, proxy.Name, id, serviceApplicationName, string.Empty, string.Empty, null, SyndicationUtility.GetReadableStatus(SyndicationStatus.LogSynchronizing), ex.Message, DateTime.Now.ToLocalTime());
			}
		}
		TrimLog(rootWeb);
	}

	private static DateTime ProcessLog(SPWeb rootWeb, XmlDataReader reader, MetadataWebServiceApplicationProxy proxy, Guid storeId, string serviceApplicationName)
	{
		DateTime dateTime = DateTime.MinValue;
		while (reader.Read())
		{
			if (reader.LocalName.Equals("AL", StringComparison.OrdinalIgnoreCase))
			{
				string objectName = null;
				string siteUrl = reader.GetString("a63");
				if (!reader.IsNull("a64"))
				{
					objectName = reader.GetString("a64");
				}
				string stage = reader.GetString("a65");
				string message = reader.GetString("a66");
				DateTime dateTime2 = reader.GetDateTime("a7");
				if (dateTime2 > dateTime)
				{
					dateTime = dateTime2;
				}
				AddLogItem(rootWeb, proxy.Name, storeId, serviceApplicationName, siteUrl, objectName, stage, null, message, dateTime2.ToLocalTime());
			}
		}
		return dateTime;
	}

	internal static void AddLogItem(SPWeb rootWeb, string proxyName, Guid storeId, string serviceApplicationName, string siteUrl, string objectName, string stage, string stageMessage, string message, DateTime createdTime)
	{
		SPList logList = HubConstants.GetLogList(rootWeb);
		SPListItem sPListItem = logList.AddItem();
		if (!string.IsNullOrEmpty(proxyName))
		{
			sPListItem[SPBuiltInFieldId.Title] = Resources.GetFormattedString("ErrorForProxy", proxyName);
		}
		sPListItem[HubConstants.FieldIdStoreId] = storeId.ToString();
		sPListItem[HubConstants.FieldIdStoreName] = serviceApplicationName;
		sPListItem[HubConstants.FieldIdSubscriberSiteUrl] = siteUrl;
		sPListItem[SyndicationUtility.FieldIdPublishedObjectName] = objectName;
		if (stageMessage == null)
		{
			try
			{
				SyndicationStatus status = (SyndicationStatus)Enum.Parse(typeof(SyndicationStatus), stage, ignoreCase: true);
				stageMessage = SyndicationUtility.GetReadableStatus(status);
			}
			catch (ArgumentException)
			{
				stageMessage = stage;
			}
		}
		sPListItem[SyndicationUtility.FieldIdFailureStage] = stageMessage;
		SyndicationUtility.AssignValueToMessageField(sPListItem, message);
		sPListItem[SyndicationUtility.FieldIdFailureTime] = createdTime;
		sPListItem.Update();
	}

	private static void TrimLog(SPWeb rootWeb)
	{
		SPList logList = HubConstants.GetLogList(rootWeb);
		if (logList == null)
		{
			ULS.SendTraceTag(1630562148u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Application log list is missing from hub site {0}", rootWeb.Url);
		}
		else
		{
			SyndicationUtility.TrimLogList(logList);
		}
	}

	private static void UpgradeHubIfOnly14ModeSite(SPSite hubSite)
	{
		if (hubSite.CompatibilityLevel != 14)
		{
			return;
		}
		SPSiteSubscription siteSubscription = hubSite.SiteSubscription;
		SPSiteSubscriptionSiteCollection sites = siteSubscription.Sites;
		int num = 0;
		foreach (SPSite item in sites)
		{
			if (item.CompatibilityLevel == 14)
			{
				num = checked(num + 1);
				ULS.SendTraceTag(6676820u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Found 14-mode site {0}", item.ID);
			}
			if (num > 1)
			{
				break;
			}
		}
		if (num == 1)
		{
			ULS.SendTraceTag(6676821u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Content Type Hub {0} is the only 14-mode site. Triggering upgrade", hubSite.Url);
			try
			{
				hubSite.QueueForNightlyVersionUpgrade(sendEmail: false);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(6676822u, ULSCat.msoulscat_OSRV_Taxonomy, ex, "Error while upgrading content type hub");
			}
		}
	}
}
