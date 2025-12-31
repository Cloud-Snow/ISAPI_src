using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.ServiceModel;
using System.Text;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Discovery.Internal;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Discovery;

internal abstract class BaseSource
{
	internal const string FileSharePrefix = "file:";

	internal const string PathMatchFormat = "Path=\"{0}\"";

	internal const string PathDoubleMatchFormat = "(Path=\"{0}\" OR Path=\"{1}\")";

	internal const string PathStartsWithMatchFormat = "Path:\"{0}\"";

	internal const string WebExactMatchFormat = "WebId:\"{0}\" AND (contentclass=\"STS_Web\" OR contentclass=\"STS_Site\")";

	internal const string SiteAndWebExactMatchFormat = "SiteId:\"{0}\" AND WebId:\"{1}\" AND (contentclass=\"STS_Web\" OR contentclass=\"STS_Site\")";

	internal const string MultipleSiteCollectionSearch = "Path:\"{0}\" AND contentclass=\"STS_Site\"";

	internal const string WebContentClass = "STS_Web";

	internal const string SiteContentClass = "STS_Site";

	internal const string ExchangeSourceType = "exchange";

	private Case m_parentCase;

	private SPListItem m_sourceItem;

	private List<Custodian> m_custodianList;

	private Source m_parent;

	private bool? m_hasSiteIdField = null;

	internal string PreservationStatus => (string)m_sourceItem[DlcFieldIds.EDiscoveryPreservationStatus];

	internal DiscoveryStatus PreservationStatusTyped => (DiscoveryStatus)m_sourceItem[DlcFieldIds.EDiscoveryRawStatus];

	internal bool IsMailbox => m_sourceItem.ContentTypeId.IsChildOf(DlcContentTypeIds.Mailbox);

	internal bool IsLocation => m_sourceItem.ContentTypeId.IsChildOf(LocationContentTypeId);

	internal abstract SPContentTypeId LocationContentTypeId { get; }

	internal Case ParentCase
	{
		get
		{
			if (m_parentCase == null)
			{
				m_parentCase = new Case(m_sourceItem.Web);
			}
			return m_parentCase;
		}
	}

	internal string Name
	{
		get
		{
			return m_sourceItem[DlcFieldIds.EDiscoveryName] as string;
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryName] = value;
		}
	}

	internal string DisplayId
	{
		get
		{
			return m_sourceItem[DlcFieldIds.EDiscoveryDisplayId] as string;
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryDisplayId] = value;
		}
	}

	internal string ContainerId
	{
		get
		{
			return m_sourceItem[DlcFieldIds.EDiscoveryContainer] as string;
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryContainer] = value;
		}
	}

	internal Guid SiteId
	{
		get
		{
			if (IsLocation && HasSiteIdField)
			{
				return new Guid((string)m_sourceItem[DlcFieldIds.EDiscoverySiteId]);
			}
			return Guid.Empty;
		}
		set
		{
			if (IsLocation)
			{
				if (HasSiteIdField)
				{
					m_sourceItem[DlcFieldIds.EDiscoverySiteId] = value.ToString();
				}
				return;
			}
			throw new InvalidOperationException("SiteId is only settable on a Location");
		}
	}

	internal Guid WebId
	{
		get
		{
			if (IsLocation)
			{
				return new Guid((string)m_sourceItem[DlcFieldIds.EDiscoveryWebId]);
			}
			return Guid.Empty;
		}
		set
		{
			if (IsLocation)
			{
				m_sourceItem[DlcFieldIds.EDiscoveryWebId] = value.ToString();
				return;
			}
			throw new InvalidOperationException("WebId is only settable on a Location");
		}
	}

	internal Guid FederationId
	{
		get
		{
			return new Guid((string)m_sourceItem[DlcFieldIds.EDiscoveryFederationId]);
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryFederationId] = value.ToString();
		}
	}

	internal Guid ExternalFederationId
	{
		get
		{
			return new Guid((string)m_sourceItem[DlcFieldIds.EDiscoveryExternalFederationId]);
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryExternalFederationId] = value.ToString();
		}
	}

	internal string SourceTypeDisplayName => (string)m_sourceItem[DlcFieldIds.EDiscoverySourceType];

	internal string PreservationHistory
	{
		get
		{
			return (string)m_sourceItem[DlcFieldIds.EDiscoveryErrorLog];
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryErrorLog] = value;
		}
	}

	internal Guid SourceId => m_sourceItem.UniqueId;

	internal DateTime LastIndexedTime
	{
		get
		{
			object obj = m_sourceItem[DlcFieldIds.EDiscoveryLastIndexedTime];
			if (obj != null)
			{
				return (DateTime)m_sourceItem[DlcFieldIds.EDiscoveryLastIndexedTime];
			}
			return DateTime.MinValue;
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryLastIndexedTime] = value;
		}
	}

	internal string ItemErrors
	{
		get
		{
			return (string)m_sourceItem[DlcFieldIds.EDiscoveryItemErrors];
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryItemErrors] = value;
		}
	}

	internal string SharePointSiteErrors
	{
		get
		{
			return (string)m_sourceItem[DlcFieldIds.EDiscoverySharePointSiteErrors];
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoverySharePointSiteErrors] = value;
		}
	}

	internal string CrawlErrorPercent
	{
		get
		{
			return (string)m_sourceItem[DlcFieldIds.EDiscoveryCrawlErrorPercent];
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryCrawlErrorPercent] = value;
		}
	}

	internal bool IsMembershipGroup
	{
		get
		{
			if (m_sourceItem.ParentList.TemplateFeatureId != DlcFeatureIds.EDiscoveryDataLossPrevention && m_sourceItem[DlcFieldIds.EDiscoveryIsMembershipGroup] != null)
			{
				return (bool)m_sourceItem[DlcFieldIds.EDiscoveryIsMembershipGroup];
			}
			return false;
		}
		set
		{
			m_sourceItem[DlcFieldIds.EDiscoveryIsMembershipGroup] = value;
		}
	}

	internal virtual IList<Custodian> Custodians
	{
		get
		{
			EnsureCustodians();
			return m_custodianList.AsReadOnly();
		}
	}

	internal virtual CustodianCollection Custodians_Client => (CustodianCollection)Custodians;

	internal SourceType SourceType => (SourceType)m_sourceItem[DlcFieldIds.EDiscoveryRawSourceType];

	public string CanonicalId => DiscoveryObjectFactory.CreateObjectId(m_parent);

	internal bool BlockDelete
	{
		get
		{
			bool returnValue = PreservationStatusTyped == DiscoveryStatus.InProgress || PreservationStatusTyped == DiscoveryStatus.Pending || PreservationStatusTyped == DiscoveryStatus.PartiallyOnHold || PreservationStatusTyped == DiscoveryStatus.OnFilteredHold || PreservationStatusTyped == DiscoveryStatus.OnHold;
			if (!returnValue && PreservationStatusTyped == DiscoveryStatus.Failed)
			{
				SPQuery sPQuery = new SPQuery();
				StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query><Where><Eq><FieldRef ID=\"");
				stringBuilder.Append(DlcFieldIds.EDiscoverySourceId);
				stringBuilder.Append("\"></FieldRef><Value Type=\"Integer\">");
				stringBuilder.Append(ItemId.ToString(CultureInfo.InvariantCulture));
				stringBuilder.Append("</Value></Eq></Where>");
				stringBuilder.Append(ContentIterator.ItemEnumerationOrderByIDDesc);
				stringBuilder.Append("</Query></View>");
				sPQuery.ViewXml = stringBuilder.ToString();
				Dictionary<Guid, bool> processedHolds = new Dictionary<Guid, bool>();
				ContentIterator ci = new ContentIterator();
				ci.ProcessListItems(ParentCase.SourceInstanceList, sPQuery, delegate(SPListItem item)
				{
					Guid key = new Guid((string)item[DlcFieldIds.EDiscoveryHoldId]);
					if (!processedHolds.ContainsKey(key) && int.TryParse(item[DlcFieldIds.EDiscoveryPreservationStatus] as string, out var result) && (result == 5 || result == 3 || result == 2 || result == 6 || result == 4))
					{
						returnValue = true;
						ci.Cancel = true;
					}
					processedHolds[key] = true;
				}, null);
			}
			return returnValue;
		}
	}

	internal SPListItem Item => m_sourceItem;

	internal int ItemId => m_sourceItem.ID;

	internal bool HasSiteIdField
	{
		get
		{
			if (!m_hasSiteIdField.HasValue)
			{
				m_hasSiteIdField = m_sourceItem.ParentList.Fields.Contains(DlcFieldIds.EDiscoverySiteId);
			}
			return m_hasSiteIdField.Value;
		}
	}

	private bool IsUnique
	{
		get
		{
			Source source;
			if (IsLocation)
			{
				if (WebId != Guid.Empty)
				{
					return !ParentCase.TryGetLocationBySiteIdAndWebId(SiteId, WebId, out source);
				}
				return !ParentCase.TryGetSourceByContainerId(ContainerId, out source);
			}
			return !ParentCase.TryGetSourceByContainerId(ContainerId, out source);
		}
	}

	private SPQuery QueryForAllStatus
	{
		get
		{
			SPQuery sPQuery = new SPQuery();
			StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query><Where><Eq><FieldRef ID=\"");
			stringBuilder.Append(DlcFieldIds.EDiscoverySourceId);
			stringBuilder.Append("\"></FieldRef><Value Type=\"Integer\">");
			stringBuilder.Append(ItemId.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("</Value></Eq></Where>");
			stringBuilder.Append(ContentIterator.ItemEnumerationOrderByIDDesc);
			stringBuilder.Append("</Query></View>");
			sPQuery.ViewXml = stringBuilder.ToString();
			return sPQuery;
		}
	}

	internal BaseSource(SPListItem item, Case parentCase, Source parent)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		m_parent = parent;
		m_sourceItem = item;
		m_parentCase = parentCase;
	}

	internal void Update()
	{
		bool flag = false;
		if (m_sourceItem.ID == 0)
		{
			flag = true;
			ParentCase.CaseStatistics.IncrementSourceStatusCount(PreservationStatusTyped);
			if (!IsUnique)
			{
				throw new DiscoveryDuplicateSourceException();
			}
			UpdateErrorInfo();
		}
		m_sourceItem.Update();
		ParentCase.CaseStatistics.WriteStatistics();
		if (flag)
		{
			m_parent.SourceCreated();
		}
	}

	internal void Delete()
	{
		if (BlockDelete)
		{
			throw new DiscoveryException("Cannot delete if BlockDelete is true");
		}
		m_parent.SourceDeleting();
		m_sourceItem.Delete();
	}

	internal virtual void AddCustodian(Custodian custodianToAdd)
	{
		if (custodianToAdd == null)
		{
			throw new ArgumentNullException("custodianToAdd");
		}
		SPFieldLookupValueCollection sPFieldLookupValueCollection = GetCustodianLookupTyped();
		if (sPFieldLookupValueCollection != null)
		{
			if (sPFieldLookupValueCollection.ContainsId(custodianToAdd.Id))
			{
				return;
			}
		}
		else
		{
			sPFieldLookupValueCollection = new SPFieldLookupValueCollection();
		}
		SPFieldLookupValue item = new SPFieldLookupValue(custodianToAdd.Id, string.Empty);
		sPFieldLookupValueCollection.Add(item);
		m_sourceItem[DlcFieldIds.EDiscoveryCustodians] = sPFieldLookupValueCollection;
		m_custodianList = null;
	}

	internal void UpdateErrorInfo()
	{
		if (IsLocation)
		{
			UpdateSharePointErrorInfo();
		}
	}

	private void UpdateSharePointErrorInfo()
	{
		SearchServiceApplicationProxy searchApplicationProxy = Microsoft.Office.DocumentManagement.CommonUtility.GetSearchApplicationProxy(ParentCase.DiscoveryConsole);
		try
		{
			Guid value = Microsoft.Office.Server.Utilities.SPServiceApplicationUtilities.DefaultPartitionId;
			if (!ContainerId.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
			{
				value = ((SPContext.Current.Site.SiteSubscription != null) ? ((Guid)SPContext.Current.Site.SiteSubscription.Id) : Microsoft.Office.Server.Utilities.SPServiceApplicationUtilities.DefaultPartitionId);
			}
			DataTable crawledUrls = searchApplicationProxy.GetCrawledUrls(value, getCountOnly: true, 2147483647L, ContainerId, isLike: true, -1, 2, -1, DateTime.MinValue, DateTime.MaxValue);
			DataTable crawledUrls2 = searchApplicationProxy.GetCrawledUrls(value, getCountOnly: true, 2147483647L, ContainerId, isLike: true, -1, 1, -1, DateTime.MinValue, DateTime.MaxValue);
			DataTable crawledUrls3 = searchApplicationProxy.GetCrawledUrls(value, getCountOnly: true, 2147483647L, ContainerId, isLike: true, -1, -1, -1, DateTime.MinValue, DateTime.MaxValue);
			DataTable crawledUrls4 = searchApplicationProxy.GetCrawledUrls(value, getCountOnly: true, 2147483647L, ContainerId, isLike: true, -1, 4, -1, DateTime.MinValue, DateTime.MaxValue);
			int num = 0;
			int count;
			bool crawledUrlsCount = GetCrawledUrlsCount(crawledUrls, out count);
			int count2;
			bool crawledUrlsCount2 = GetCrawledUrlsCount(crawledUrls2, out count2);
			if (crawledUrlsCount && crawledUrlsCount2)
			{
				num = count + count2;
				ItemErrors = num.ToString(CultureInfo.CurrentCulture);
			}
			else
			{
				ItemErrors = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCrawlLogReadError;", null, m_sourceItem.Web.Language);
			}
			int count3;
			bool crawledUrlsCount3 = GetCrawledUrlsCount(crawledUrls3, out count3);
			if (crawledUrlsCount && crawledUrlsCount2 && crawledUrlsCount3)
			{
				double num2 = 0.0;
				if (count3 > 0)
				{
					num2 = (double)num / (double)count3 * 100.0;
				}
				CrawlErrorPercent = num2.ToString("N2", CultureInfo.CurrentCulture);
			}
			else
			{
				CrawlErrorPercent = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCrawlLogReadError;", null, m_sourceItem.Web.Language);
			}
			if (GetCrawledUrlsCount(crawledUrls4, out var count4))
			{
				SharePointSiteErrors = count4.ToString(CultureInfo.CurrentCulture);
			}
			else
			{
				SharePointSiteErrors = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCrawlLogReadError;", null, m_sourceItem.Web.Language);
			}
			DataTable crawledUrls5 = searchApplicationProxy.GetCrawledUrls(value, getCountOnly: false, 1L, ContainerId, isLike: true, -1, -1, -1, DateTime.MinValue, DateTime.MaxValue);
			if (crawledUrls5 != null && crawledUrls5.Rows.Count > 0)
			{
				try
				{
					int result = 0;
					bool flag = int.TryParse(crawledUrls5.Rows[0]["ContentSourceID"].ToString(), out result);
					if (flag && result > 0)
					{
						crawledUrls5 = searchApplicationProxy.GetCrawledUrls(value, getCountOnly: false, 1L, ContainerId, isLike: true, result, -1, -1, DateTime.MinValue, DateTime.MaxValue);
						if (crawledUrls5 != null && crawledUrls5.Rows.Count == 1 && DateTime.TryParse(crawledUrls5.Rows[0]["TimeStamp"].ToString(), out var result2))
						{
							LastIndexedTime = SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime(result2);
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(4059875u, ULSCat.msoulscat_DLC_Discovery, ex, "Error while parsing LastCrawlTime {0}", crawledUrls5.Rows[0]["TimeStamp"].ToString());
				}
			}
		}
		catch (Exception ex2)
		{
			CrawlErrorPercent = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCrawlLogReadError;", null, m_sourceItem.Web.Language);
			ItemErrors = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCrawlLogReadError;", null, m_sourceItem.Web.Language);
			SharePointSiteErrors = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCrawlLogReadError;", null, m_sourceItem.Web.Language);
			ULS.SendExceptionTag(4059904u, ULSCat.msoulscat_DLC_Discovery, ex2, "{0}", "Error while updating crawl log error info");
		}
		m_sourceItem.Update();
	}

	internal virtual void RemoveCustodian(Custodian custodianToRemove)
	{
		if (custodianToRemove == null)
		{
			throw new ArgumentNullException("custodianToRemove");
		}
		SPFieldLookupValueCollection custodianLookupTyped = GetCustodianLookupTyped();
		if (custodianLookupTyped == null)
		{
			return;
		}
		for (int i = 0; i < custodianLookupTyped.Count; i++)
		{
			if (custodianLookupTyped[i].LookupId == custodianToRemove.Id)
			{
				custodianLookupTyped.RemoveAt(i);
				m_sourceItem[DlcFieldIds.EDiscoveryCustodians] = custodianLookupTyped;
				break;
			}
		}
	}

	internal void RetryFailedRequests()
	{
		if (PreservationStatusTyped != DiscoveryStatus.Failed)
		{
			throw new InvalidOperationException("Source has no failed requests");
		}
		ULS.SendTraceTag(7647631u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Retrying Failed Sources");
		Dictionary<Guid, bool> processedHolds = new Dictionary<Guid, bool>();
		SearchServiceApplicationProxy proxy = Microsoft.Office.DocumentManagement.CommonUtility.GetSearchApplicationProxy(Item.Web.Site);
		if (proxy != null)
		{
			ContentIterator contentIterator = new ContentIterator();
			contentIterator.ProcessListItems(ParentCase.SourceInstanceList, QueryForAllStatus, delegate(SPListItem item)
			{
				Guid holdId = default(Guid);
				ref Guid reference = ref holdId;
				reference = new Guid((string)item[DlcFieldIds.EDiscoveryHoldId]);
				if (!processedHolds.ContainsKey(holdId))
				{
					ULS.SendTraceTag(7647632u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Retry: Processing Hold Id: {0}", holdId);
					if (int.TryParse(item[DlcFieldIds.EDiscoveryPreservationStatus] as string, out var result) && result == 7)
					{
						if (ParentCase.TryGetSourceGroupByHoldId(holdId, out var sourceGroup))
						{
							ULS.SendTraceTag(7647633u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Retry: Processing Souce Group for HoldId: {0}", holdId);
							List<DiscoveryAction> list = new List<DiscoveryAction>();
							SPListItem item2;
							DiscoveryAction discoveryAction = sourceGroup.GetDiscoveryAction((DiscoveryActionType)item[DlcFieldIds.EDiscoveryActionType], m_parent, out item2);
							list.Add(discoveryAction);
							DiscoveryActionStatus[] array = null;
							try
							{
								array = proxy.InvokeDiscoveryActions(ParentCase.DiscoveryConsole, list.ToArray());
							}
							catch (CommunicationException ex)
							{
								ULS.SendTraceTag(4059905u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Retry: Failed to connect to search service: {0}", ex.ToString());
							}
							bool flag = false;
							if (array != null)
							{
								ULS.SendTraceTag(4059906u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Retry: {0} results returned from discovery web service", array.Length);
								DiscoveryActionStatus[] array2 = array;
								foreach (DiscoveryActionStatus discoveryActionStatus in array2)
								{
									item2[DlcFieldIds.EDiscoveryPreservationStatus] = (int)discoveryActionStatus.Status;
									item2.Update();
									UpdateLogAndPreservationStatus(sourceGroup, discoveryAction.ActionType, discoveryActionStatus.Status, discoveryActionStatus.ErrorMessage);
									flag = true;
								}
							}
							else
							{
								ULS.SendTraceTag(7647634u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Retry: Got empty status for HoldId: {0}", holdId);
							}
							if (!flag)
							{
								ULS.SendTraceTag(4059907u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "InvokeDiscoveryActions returned null");
								item2[DlcFieldIds.EDiscoveryPreservationStatus] = 7;
								item2.Update();
							}
						}
						else
						{
							ULS.SendTraceTag(7647635u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Retry: Unable to find Source Group for HoldId: {0}", holdId);
							string errorMessage2 = string.Empty;
							CultureUtility.RunWithWebCulture(ParentCase.CaseWeb, delegate
							{
								errorMessage2 = Utility.GetFormatedResxResourceString(m_sourceItem.Web, "$Resources:dlccore,EdiscoverySourceGroupDoesNotExistError;", holdId);
							});
							AppendFailedRetryHoldMessage(errorMessage2);
						}
					}
					else
					{
						ULS.SendTraceTag(7647636u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Retry: Skip processing Source since it's not failed for HoldId: {0}", holdId);
					}
				}
				processedHolds[holdId] = true;
			}, null);
			if (processedHolds.Count == 0)
			{
				ULS.SendTraceTag(7647637u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Retry: No Holds were retried");
			}
		}
		else
		{
			ULS.SendTraceTag(4059908u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Could not retry preservation because proxy is null");
			string errorMessage = string.Empty;
			CultureUtility.RunWithWebCulture(ParentCase.CaseWeb, delegate
			{
				errorMessage = Utility.GetFormatedResxResourceString(m_sourceItem.Web, "$Resources:dlccore,EDiscoveryFailedToConnectToSearch;");
			});
			AppendFailedRetryHoldMessage(errorMessage);
		}
	}

	internal void SetFieldValue(string fieldName, object value)
	{
		m_sourceItem[fieldName] = value;
	}

	internal void UpdateLogAndPreservationStatus(SourceGroup collectionCausingUpdate, DiscoveryActionType actionType, DiscoveryStatus currentStatus, string errorMessage)
	{
		ULS.SendTraceTag(4059909u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Beginning update on log and preservation status");
		DiscoveryStatus highestStatus = DiscoveryStatus.NotOnHold;
		Dictionary<Guid, bool> processedHolds = new Dictionary<Guid, bool>();
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(ParentCase.SourceInstanceList, QueryForAllStatus, delegate(SPListItem item)
		{
			Guid guid = new Guid((string)item[DlcFieldIds.EDiscoveryHoldId]);
			ULS.SendTraceTag(4059910u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Item Found, Hold: {0}, Value: {1}, ID: {2}", guid, item[DlcFieldIds.EDiscoveryPreservationStatus], item.ID.ToString(CultureInfo.InvariantCulture));
			if (!processedHolds.ContainsKey(guid) && int.TryParse(item[DlcFieldIds.EDiscoveryPreservationStatus] as string, out var result) && result > (int)highestStatus)
			{
				highestStatus = (DiscoveryStatus)result;
			}
			processedHolds[guid] = true;
		}, null);
		ULS.SendTraceTag(4059911u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Trying to set status to {0}", highestStatus.ToString());
		SetPreservationStatus(highestStatus);
		AppendPreservationMessage(collectionCausingUpdate, actionType, currentStatus, errorMessage, highestStatus);
		Update();
		ULS.SendTraceTag(4059912u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Ending update on log and preservation status");
	}

	internal void SetSourceType(SourceType type)
	{
		m_sourceItem[DlcFieldIds.EDiscoveryRawSourceType] = (int)type;
		switch (type)
		{
		case SourceType.Exchange:
			m_sourceItem[DlcFieldIds.EDiscoverySourceType] = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryExchangeSourceType;", null, m_sourceItem.Web.Language);
			break;
		case SourceType.SharePointLegacy:
			m_sourceItem[DlcFieldIds.EDiscoverySourceType] = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoverySharePointLegacySourceType;", null, m_sourceItem.Web.Language);
			break;
		case SourceType.SharePoint15:
			m_sourceItem[DlcFieldIds.EDiscoverySourceType] = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoverySharePoint15SourceType;", null, m_sourceItem.Web.Language);
			break;
		case SourceType.FileShare:
			m_sourceItem[DlcFieldIds.EDiscoverySourceType] = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryFileShareSourceType;", null, m_sourceItem.Web.Language);
			break;
		default:
			throw new ArgumentException("type");
		}
	}

	internal void SetPreservationStatus(DiscoveryStatus status)
	{
		if (m_sourceItem.ID != 0 && m_sourceItem[DlcFieldIds.EDiscoveryRawStatus] != null && (int)m_sourceItem[DlcFieldIds.EDiscoveryRawStatus] != (int)status)
		{
			DiscoveryStatus discoveryStatus = (DiscoveryStatus)m_sourceItem[DlcFieldIds.EDiscoveryRawStatus];
			ParentCase.CaseStatistics.DecrementSourceStatusCount(discoveryStatus);
			ParentCase.CaseStatistics.IncrementSourceStatusCount(status);
			ULS.SendTraceTag(7200776u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Updating status from {0} to {1}", discoveryStatus.ToString(), status.ToString());
		}
		m_sourceItem[DlcFieldIds.EDiscoveryPreservationStatus] = GetDiscoveryStatusAsString(status, m_sourceItem.Web.Language);
		m_sourceItem[DlcFieldIds.EDiscoveryRawStatus] = (int)status;
	}

	private static string GetDiscoveryStatusAsString(DiscoveryStatus status, uint locale)
	{
		switch (status)
		{
		case DiscoveryStatus.CannotHold:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCannotPreserve;", null, locale);
		case DiscoveryStatus.Failed:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryFailedPreserve;", null, locale);
		case DiscoveryStatus.Pending:
		case DiscoveryStatus.InProgress:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryInProgress;", null, locale);
		case DiscoveryStatus.NotOnHold:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryNotPreserved;", null, locale);
		case DiscoveryStatus.PartiallyOnHold:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryPartiallyPreserved;", null, locale);
		case DiscoveryStatus.OnFilteredHold:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryFilteredPreserved;", null, locale);
		case DiscoveryStatus.OnHold:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryPreserved;", null, locale);
		case DiscoveryStatus.TimedOut:
			return SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryTimedOut;", null, locale);
		default:
			throw new ArgumentException("status");
		}
	}

	private static string GetDiscoveryActionTypeAsString(DiscoveryActionType actionType, uint locale)
	{
		return actionType switch
		{
			DiscoveryActionType.CreateHold => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCreateHold;", null, locale), 
			DiscoveryActionType.ReleaseHold => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryReleaseHold;", null, locale), 
			DiscoveryActionType.UpdateHold => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryUpdateHold;", null, locale), 
			_ => throw new ArgumentException("actionType"), 
		};
	}

	private void EnsureCustodians()
	{
		if (m_custodianList != null)
		{
			return;
		}
		m_custodianList = new List<Custodian>();
		SPFieldLookupValueCollection custodianLookupTyped = GetCustodianLookupTyped();
		if (custodianLookupTyped == null)
		{
			return;
		}
		foreach (SPFieldLookupValue item in custodianLookupTyped)
		{
			if (ParentCase.TryGetCustodianById(item.LookupId, out var custodian))
			{
				m_custodianList.Add(custodian);
				continue;
			}
			ULS.SendTraceTag(4059913u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Source has custodian that no longer exists: Case {0}, Source {1}", ParentCase.Id.ToString(), ItemId.ToString(CultureInfo.CurrentCulture));
		}
	}

	private SPFieldLookupValueCollection GetCustodianLookupTyped()
	{
		if (m_sourceItem.ParentList.TemplateFeatureId == DlcFeatureIds.EDiscoveryDataLossPrevention)
		{
			return new SPFieldLookupValueCollection();
		}
		SPFieldLookupValueCollection sPFieldLookupValueCollection = m_sourceItem[DlcFieldIds.EDiscoveryCustodians] as SPFieldLookupValueCollection;
		if (sPFieldLookupValueCollection == null)
		{
			string text = m_sourceItem[DlcFieldIds.EDiscoveryCustodians] as string;
			sPFieldLookupValueCollection = (string.IsNullOrEmpty(text) ? new SPFieldLookupValueCollection() : new SPFieldLookupValueCollection(text));
		}
		return sPFieldLookupValueCollection;
	}

	private void AppendFailedRetryHoldMessage(string errorMessage)
	{
		ULS.SendTraceTag(7946574u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Failed to retry preservation for source.  CaseId: {0} SourceId: {1} Error: {2}", ParentCase.Id, ItemId, errorMessage);
		string detailedMessage = string.Empty;
		CultureUtility.RunWithWebCulture(ParentCase.CaseWeb, delegate
		{
			detailedMessage = Utility.GetFormatedResxResourceString(m_sourceItem.Web, "$Resources:dlccore,EDiscoveryRetryHoldFailed;", m_sourceItem.Web.RegionalSettings.TimeZone.UTCToLocalTime(DateTime.UtcNow).ToString(), errorMessage);
		});
		PreservationHistory = PreservationHistory + detailedMessage + "\u2029\n";
		Update();
	}

	private void AppendPreservationMessage(SourceGroup collectionCausingUpdate, DiscoveryActionType actionType, DiscoveryStatus currentStatus, string errorMessage, DiscoveryStatus highestStatus)
	{
		string message = string.Empty;
		string collectionName = string.Empty;
		string collectionQuery = string.Empty;
		string text = string.Empty;
		if (collectionCausingUpdate == null)
		{
			ULS.SendTraceTag(4059914u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Collection triggering event is null");
		}
		else
		{
			text = collectionCausingUpdate.HoldId.ToString();
			collectionName = collectionCausingUpdate.Name;
			collectionQuery = collectionCausingUpdate.GetQuery(m_parent);
		}
		switch (currentStatus)
		{
		case DiscoveryStatus.Failed:
			ULS.SendTraceTag(4059915u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation failed for source.  Case ID: {0} SourceGroupId: {1} ActionType: {2}", (collectionCausingUpdate != null) ? collectionCausingUpdate.ParentCase.Id.ToString() : string.Empty, (collectionCausingUpdate != null) ? collectionCausingUpdate.ItemId.ToString(CultureInfo.InvariantCulture) : string.Empty, GetDiscoveryActionTypeAsString(actionType, m_sourceItem.Web.Language));
			switch (actionType)
			{
			case DiscoveryActionType.CreateHold:
			case DiscoveryActionType.UpdateHold:
				message = "$Resources:dlccore,EDiscoveryPreservationFailed;";
				break;
			case DiscoveryActionType.ReleaseHold:
				message = "$Resources:dlccore,EDiscoveryReleaseFailed;";
				break;
			}
			break;
		case DiscoveryStatus.Pending:
		case DiscoveryStatus.InProgress:
			switch (actionType)
			{
			case DiscoveryActionType.CreateHold:
				if (string.IsNullOrEmpty(collectionQuery))
				{
					message = "$Resources:dlccore,EDiscoveryHoldScheduled;";
				}
				else
				{
					message = "$Resources:dlccore,EDiscoveryHoldScheduledFiltered;";
				}
				break;
			case DiscoveryActionType.ReleaseHold:
				message = "$Resources:dlccore,EDiscoveryReleaseScheduled;";
				break;
			case DiscoveryActionType.UpdateHold:
				if (string.IsNullOrEmpty(collectionQuery))
				{
					message = "$Resources:dlccore,EDiscoveryUpdateHoldScheduled;";
				}
				else
				{
					message = "$Resources:dlccore,EDiscoveryUpdateHoldScheduledFiltered;";
				}
				break;
			}
			break;
		case DiscoveryStatus.NotOnHold:
		case DiscoveryStatus.OnFilteredHold:
		case DiscoveryStatus.OnHold:
		case DiscoveryStatus.PartiallyOnHold:
			switch (actionType)
			{
			case DiscoveryActionType.CreateHold:
				if (string.IsNullOrEmpty(collectionQuery))
				{
					message = "$Resources:dlccore,EDiscoveryHoldInitiated;";
				}
				else
				{
					message = "$Resources:dlccore,EDiscoveryHoldInitiatedFiltered;";
				}
				break;
			case DiscoveryActionType.ReleaseHold:
				if (highestStatus == DiscoveryStatus.OnHold || highestStatus == DiscoveryStatus.PartiallyOnHold)
				{
					message = "$Resources:dlccore,EDiscoveryReleaseInitiatedWithLeftovers;";
				}
				else if (collectionCausingUpdate != null)
				{
					message = "$Resources:dlccore,EDiscoveryReleaseInitiatedFull;";
				}
				else
				{
					message = "$Resources:dlccore,EDiscoveryReleaseInitiatedFullNoCollection;";
				}
				break;
			case DiscoveryActionType.UpdateHold:
				if (string.IsNullOrEmpty(collectionQuery))
				{
					message = "$Resources:dlccore,EDiscoveryUpdateHoldInitiated;";
				}
				else
				{
					message = "$Resources:dlccore,EDiscoveryUpdateHoldInitiatedFiltered;";
				}
				break;
			}
			break;
		}
		string detailedMessage = string.Empty;
		CultureUtility.RunWithWebCulture(ParentCase.CaseWeb, delegate
		{
			detailedMessage = Utility.GetFormatedResxResourceString(m_sourceItem.Web, message, m_sourceItem.Web.RegionalSettings.TimeZone.UTCToLocalTime(DateTime.UtcNow).ToString(), collectionName, collectionQuery, errorMessage);
		});
		ULS.SendTraceTag(4059916u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Updating Preservation History for Hold Id {0} - {1}", text, detailedMessage);
		PreservationHistory = PreservationHistory + detailedMessage + "\u2029\n";
		m_sourceItem.Audit.WriteAuditEvent(SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryAuditEventName;", null, m_sourceItem.Web.Language), Name, string.Format(CultureInfo.InvariantCulture, "<Root><Source>{0}</Source><Details>{1}</Details><Filter>{2}</Filter><Items>{3}</Items><Size>{4}</Size></Root>", XmlEncode(Name), XmlEncode(detailedMessage), XmlEncode(collectionQuery), XmlEncode((collectionCausingUpdate != null) ? collectionCausingUpdate.Items.ToString(CultureInfo.CurrentCulture) : string.Empty), XmlEncode((collectionCausingUpdate != null) ? collectionCausingUpdate.Size.ToString(CultureInfo.CurrentCulture) : string.Empty)));
	}

	private static string XmlEncode(string input)
	{
		if (string.IsNullOrEmpty(input))
		{
			return input;
		}
		return input.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
			.Replace("\"", "&quot;")
			.Replace("'", "&apos;");
	}

	private static bool GetCrawledUrlsCount(DataTable crawledUrlsTable, out int count)
	{
		count = 0;
		bool result = false;
		if (crawledUrlsTable != null && crawledUrlsTable.Rows.Count == 1)
		{
			try
			{
				result = int.TryParse(crawledUrlsTable.Rows[0]["DocumentCount"].ToString(), out count);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(4059917u, ULSCat.msoulscat_DLC_Discovery, ex, "{0}", "Error while fetching the document count from crawledurls datatable");
			}
		}
		return result;
	}
}
