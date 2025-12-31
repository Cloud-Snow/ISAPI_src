using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Net.Mime;
using System.Net.Security;
using System.Reflection;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using System.ServiceModel;
using System.Text;
using Microsoft.Exchange.WebServices.Autodiscover;
using Microsoft.Exchange.WebServices.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Discovery.Internal;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ExchangeAdapter : IExchangeAdapter, IDiscoveryFederationAdapter, IAutodiscoveryAdapter, IExchangeTeamMailBoxAdapter, IExchangeSearchAdapter, IExchangeMailAdapter
{
	internal static class ExchangeFields
	{
		public const string BccRecipients = "BccRecipients";

		public const string CcRecipients = "CcRecipients";

		public const string CreatedTime = "CreatedTime";

		public const string HasAttachment = "HasAttachment";

		public const string Id = "Id";

		public const string Importance = "Importance";

		public const string OwaLink = "OwaLink";

		public const string OwaId = "OwaId";

		public const string Preview = "Preview";

		public const string Read = "Read";

		public const string ReceivedTime = "ReceivedTime";

		public const string Sender = "Sender";

		public const string SentTime = "SentTime";

		public const string Size = "Size";

		public const string Subject = "Subject";

		public const string ToRecipients = "ToRecipients";

		public const string ExchangeExpandDl = "ExpandDl";

		public const string RefinerName = "RefinerName";

		public const string RefinementName = "RefinementName";

		public const string RefinementValue = "RefinementValue";

		public const string RefinementToken = "RefinementToken";

		public const string RefinementCount = "RefinementCount";
	}

	private class AutodiscoverTraceListener : ITraceListener
	{
		public void Trace(string traceType, string traceMessage)
		{
			ULS.SendTraceTag(1713093u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "{0}: {1}", traceType, traceMessage);
		}
	}

	internal const string BearerHeader = "Bearer";

	internal const string UserAgentString = "SharePoint/{0}";

	internal const string ManagementRole_MailboxSearch = "MailboxSearch";

	internal const string ManagementRole_LegalHold = "LegalHold";

	internal const string ManagementRole_LegalHoldApplication = "LegalHoldApplication";

	private const string DISCOVERY_ITEMPREFIX = "DISCOVERY_ITEM_";

	private const string DISCOVERY_SIZEPREFIX = "DISCOVERY_SIZE_";

	private const string DISCOVERY_NAMEPREFIX = "DISCOVERY_NAME_";

	private const string DISCOVERY_FAILPREFIX = "DISCOVERY_FAIL_";

	private const string ActionProperty_Locale = "Locale";

	private const string SearchScopeTypeAttribKey = "SearchScopeType";

	private const string SearchAllMaiboxesAttribValue = "AllMailboxes";

	internal const string ManagedScopeLogString = "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}";

	private const int MaxItemsRequested = 200;

	private const string UPN = "UPN";

	private const int tcpKeepAliveTime = 30000;

	private const int tcpKeepAliveInternal = 5000;

	private const string EWSLanguageSupportMinVersion = "15.00.0545.000";

	private const string EwsMbxSrchExAttributeSupportMinVersion = "15.00.0795.000";

	private const string TeamMailboxManagementRole = "TeamMailboxLifecycleApplication";

	private const string EmailAddressRoutingType = "SMTP";

	private const string TeamMailBoxActionLoggingString = "Action {0} on team mail box {1} linked with web {2}";

	private bool deduplication;

	private string language;

	private string sortBy;

	private int rowLimit;

	private int startRow;

	private int timeout;

	private static object lockObj = new object();

	private static bool? isEWSLanguageCompatible;

	private static string isEWSLanguageCompatibleTraceString;

	private static object mbxSrchExAttributeLockObj = new object();

	private static bool? isEwsMbxSrchExAttributeCompatible;

	private static string isEwsMbxSrchExAttributeCompatibleTraceString;

	public SearchPageDirection PageDirection { get; set; }

	public string PageItemReference { get; set; }

	public int PageSize { get; set; }

	public bool Deduplication
	{
		get
		{
			return deduplication;
		}
		set
		{
			deduplication = value;
		}
	}

	public string Language
	{
		get
		{
			return language;
		}
		set
		{
			language = value;
		}
	}

	public string SortBy
	{
		get
		{
			return sortBy;
		}
		set
		{
			sortBy = value;
		}
	}

	public int RowLimit
	{
		get
		{
			return rowLimit;
		}
		set
		{
			rowLimit = value;
		}
	}

	public int StartRow
	{
		get
		{
			return startRow;
		}
		set
		{
			startRow = value;
		}
	}

	public int Timeout
	{
		get
		{
			return timeout;
		}
		set
		{
			timeout = value;
		}
	}

	public ResultTableCollection ExecuteInboxQuery(string queryText, Dictionary<string, string> federationSettings, string[] selectProperties)
	{
		//IL_00c6: Expected O, but got Unknown
		//IL_0111: Expected O, but got Unknown
		if (federationSettings == null)
		{
			throw new ArgumentNullException("federationSettings");
		}
		if (queryText == null)
		{
			throw new ArgumentNullException("queryText");
		}
		if (selectProperties == null)
		{
			throw new ArgumentNullException("selectProperties");
		}
		ExchangeSettings exchangeSettings = new ExchangeSettings(federationSettings);
		ExchangeService exchangeService = GetExchangeService(exchangeSettings, setCredentials: true);
		ULS.SendTraceTag(4023512u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "ExchangeAdapter:ExecuteInboxQuery: Setting timeout: {0}", Timeout);
		((ExchangeServiceBase)exchangeService).Timeout = Timeout;
		ItemView view = ExchangeQueryMapper.GetView(RowLimit, selectProperties);
		view.Traversal = (ItemTraversal)1;
		((PagedView)view).Offset = StartRow;
		FindItemsResults<Item> val = null;
		try
		{
			using (new SPMonitoredScope("ExecuteInboxQuery-FindItems"))
			{
				val = exchangeService.FindItems((WellKnownFolderName)10, queryText, (ViewBase)(object)view);
			}
		}
		catch (ServiceRequestException ex)
		{
			ServiceRequestException ex2 = ex;
			ULS.SendTraceTag(4023513u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "ExchangeAdapter:ExecuteInboxQuery ServiceRequestException when calling FindItems. Exception: {0} {1}", ((Exception)(object)ex2).Message, ((Exception)(object)ex2).StackTrace);
			LogInnerException((Exception)(object)ex2);
			LogExchangeResponseInfo(exchangeService);
			throw new ExchangeConnectionException();
		}
		catch (ServiceValidationException ex3)
		{
			ServiceValidationException ex4 = ex3;
			ULS.SendTraceTag(4023514u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "ExchangeAdapter:ExecuteInboxQuery ServiceValidationException when calling FindItems. Exception: {0} {1}", ((Exception)(object)ex4).Message, ((Exception)(object)ex4).StackTrace);
			throw new QueryMalformedException((Exception)(object)ex4);
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(4023515u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, "ExchangeAdapter:ExecuteInboxQuery Exception when calling FindItems. Exception: {0} {1}", ex5.Message, ex5.StackTrace);
			throw new CommunicationException();
		}
		ResultTableCollection resultTableCollection = new ResultTableCollection();
		if (val != null && val.TotalCount > 0)
		{
			ULS.SendTraceTag(4023516u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Received # {0} results from exchange for query {1}", val.TotalCount, queryText);
			Dictionary<string, AlternateId> convertedIdMap = null;
			if (ExchangeQueryMapper.OwaIdRequested(selectProperties))
			{
				if (federationSettings.ContainsKey("UPN"))
				{
					string text = federationSettings["UPN"];
					if (!string.IsNullOrWhiteSpace(text))
					{
						try
						{
							convertedIdMap = ConvertIds(val, text, (Func<IEnumerable<AlternateId>, IdFormat, ServiceResponseCollection<ConvertIdResponse>>)exchangeService.ConvertIds);
						}
						catch (Exception ex6)
						{
							ULS.SendTraceTag(4023517u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "ExchangeAdapter: convertion of ids failed: {0} {1}", ex6.Message, ex6.StackTrace);
						}
					}
					else
					{
						ULS.SendTraceTag(4023518u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "Empty UPN, cant convert EWS ids");
					}
				}
				else
				{
					ULS.SendTraceTag(4023519u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "DId not find UPN in federation keys, cant convert EWS ids");
				}
			}
			ExchangeResultMapper exchangeResultMapper = new ExchangeResultMapper(exchangeService.Url);
			ResultTable relevantResultsTable = exchangeResultMapper.GetRelevantResultsTable(val, convertedIdMap);
			resultTableCollection.Add(relevantResultsTable);
		}
		return resultTableCollection;
	}

	public ResultTableCollection ExecuteDiscoveryQuery(string queryText, List<string> properties, List<string> refinements, string sourcesXml, Dictionary<string, string> federationSettings, string queryLanguage)
	{
		//IL_024b: Expected O, but got Unknown
		//IL_038d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0393: Invalid comparison between Unknown and I4
		//IL_03a3: Unknown result type (might be due to invalid IL or missing references)
		//IL_03a9: Invalid comparison between Unknown and I4
		//IL_0111: Unknown result type (might be due to invalid IL or missing references)
		//IL_0118: Expected O, but got Unknown
		//IL_015a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0475: Unknown result type (might be due to invalid IL or missing references)
		ResultTableCollection resultTableCollection = null;
		ExchangeSettings exchangeSettings = new ExchangeSettings(federationSettings);
		ExchangeService exchangeService = GetExchangeService(exchangeSettings, setCredentials: true, "MailboxSearch", "MailboxSearch");
		((ExchangeServiceBase)exchangeService).Timeout = Timeout;
		SetTcpKeepAlive(exchangeService.Url, ((ExchangeServiceBase)exchangeService).WebProxy);
		ResultTable resultTable = null;
		ResultTable resultTable2 = null;
		long num = 0L;
		ulong num2 = 0uL;
		bool includeSearchAllOnEmptyQuery = false;
		if (string.IsNullOrEmpty(queryText) && (properties == null || properties.Count == 0) && (refinements == null || refinements.Count == 0))
		{
			includeSearchAllOnEmptyQuery = true;
		}
		DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(queryText, properties, refinements, sourcesXml);
		Dictionary<string, List<DiscoverySearchExchangeQuery>> discoverySearchExchangeKQLQuery = discoverySearchKQLQueryBuilder.GetDiscoverySearchExchangeKQLQuery(includeSearchAllOnEmptyQuery);
		if (discoverySearchExchangeKQLQuery.Count > 1)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Discovery_ErrorCallingExchange));
		}
		int num3 = startRow + rowLimit;
		foreach (string key in discoverySearchExchangeKQLQuery.Keys)
		{
			List<DiscoverySearchExchangeQuery> list = discoverySearchExchangeKQLQuery[key];
			MailboxQuery[] array = (MailboxQuery[])(object)new MailboxQuery[list.Count];
			for (int i = 0; i < list.Count; i++)
			{
				array[i] = BuildExchangeMailboxQuery(list[i], exchangeService);
			}
			ServiceResponseCollection<SearchMailboxesResponse> val = null;
			Exception ex = null;
			SearchMailboxesParameters val2 = new SearchMailboxesParameters();
			val2.SearchQueries = array;
			val2.ResultType = (SearchResultType)1;
			val2.SortBy = sortBy;
			val2.SortOrder = (SortDirection)0;
			val2.PageSize = ((num3 < 200) ? num3 : 200);
			val2.PageDirection = PageDirection;
			val2.PageItemReference = PageItemReference;
			val2.PerformDeduplication = Deduplication;
			if (IsEWSLanguageCompatible(exchangeService))
			{
				SetLanguageParameter(val2, queryLanguage);
			}
			ULS.SendTraceTag(2472017u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "ExchangeAdapter: Executing above query with PerformDeduplication: {0}, PageSize: {1}, StartRow: {2}, RowLimit: {3}, Language: {4}", val2.PerformDeduplication, val2.PageSize, startRow, rowLimit, queryLanguage);
			try
			{
				using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}", new object[2] { "SearchMailboxes", exchangeService.Url })))
				{
					val = exchangeService.SearchMailboxes(val2);
					LogCorrelationInfo((ExchangeServiceBase)(object)exchangeService);
				}
			}
			catch (ServiceRequestException ex2)
			{
				ServiceRequestException ex3 = ex2;
				ULS.SendTraceTag(1713090u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, DiscoveryFederationConstants.ErrorServiceRequestExceptionFromExchange, "ExecuteDiscoveryQuery", ((Exception)(object)ex3).Message, ((Exception)(object)ex3).StackTrace);
				LogInnerException((Exception)(object)ex3);
				LogExchangeResponseInfo(exchangeService);
				throw new ExchangeConnectionException();
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1892771u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, "Exception in exchange SearchMailboxes call: Message - {0}, StackTrace - {1}", ex4.Message, ex4.StackTrace);
				ex = ex4;
			}
			resultTableCollection = new ResultTableCollection();
			DataTable dataTable = CreateDataTable();
			DataTable dataTable2 = CreateRefinementDataTable();
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			if (val == null || val.Count != 1)
			{
				string text = "query response from Exchange contains " + ((val == null) ? "NULL" : (val.Count + "results"));
				ULS.SendTraceTag(2229136u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, "Exception in exchange SearchMailboxes call: {0}", text);
				throw new SPException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.Discovery_ErrorHoldIdNotSame), new object[1] { text }));
			}
			SearchMailboxesResponse val3 = val[0];
			if ((int)((ServiceResponse)val3).Result != 2)
			{
				SearchMailboxesResult searchResult = val3.SearchResult;
				if ((int)searchResult.ResultType == 1)
				{
					if (searchResult.PreviewItems != null && searchResult.PreviewItems.Length > 0)
					{
						int num4 = 0;
						SearchPreviewItem[] previewItems = searchResult.PreviewItems;
						foreach (SearchPreviewItem val4 in previewItems)
						{
							if (num4 >= startRow && num4 < num3)
							{
								DataRow dataRow = dataTable.NewRow();
								dataRow["BccRecipients"] = val4.BccRecipients;
								dataRow["CcRecipients"] = val4.CcRecipients;
								dataRow["CreatedTime"] = val4.CreatedTime;
								dataRow["HasAttachment"] = val4.HasAttachment;
								dataRow["Id"] = val4.Id;
								dataRow["Importance"] = val4.Importance;
								dataRow["OwaLink"] = val4.OwaLink;
								dataRow["Preview"] = val4.Preview;
								dataRow["Read"] = val4.Read;
								dataRow["ReceivedTime"] = val4.ReceivedTime;
								dataRow["Sender"] = val4.Sender;
								dataRow["SentTime"] = val4.SentTime;
								dataRow["Size"] = val4.Size;
								dataRow["Subject"] = val4.Subject;
								dataRow["ToRecipients"] = val4.ToRecipients;
								dataTable.Rows.Add(dataRow);
							}
							else if (num4 >= startRow + rowLimit)
							{
								break;
							}
							num4++;
						}
						num += searchResult.ItemCount;
						num2 += searchResult.Size;
					}
					if (searchResult.Refiners != null && searchResult.Refiners.Length > 0)
					{
						SearchRefinerItem[] refiners = searchResult.Refiners;
						foreach (SearchRefinerItem val5 in refiners)
						{
							DataRow dataRow2 = dataTable2.NewRow();
							dataRow2["RefinerName"] = val5.Name;
							dataRow2["RefinementName"] = val5.Value;
							dataRow2["RefinementValue"] = val5.Value;
							dataRow2["RefinementToken"] = val5.Value;
							dataRow2["RefinementCount"] = val5.Count;
							dataTable2.Rows.Add(dataRow2);
						}
					}
					if (searchResult.MailboxStats != null && searchResult.MailboxStats.Length > 0)
					{
						MailboxStatisticsItem[] mailboxStats = searchResult.MailboxStats;
						foreach (MailboxStatisticsItem val6 in mailboxStats)
						{
							dictionary["DISCOVERY_ITEM_" + val6.MailboxId] = val6.ItemCount;
							dictionary["DISCOVERY_SIZE_" + val6.MailboxId] = val6.Size;
							dictionary["DISCOVERY_NAME_" + val6.MailboxId] = val6.DisplayName;
						}
					}
					if (searchResult.FailedMailboxes != null && searchResult.FailedMailboxes.Length > 0)
					{
						FailedSearchMailbox[] failedMailboxes = searchResult.FailedMailboxes;
						foreach (FailedSearchMailbox val7 in failedMailboxes)
						{
							dictionary["DISCOVERY_FAIL_" + val7.Mailbox] = val7.ErrorMessage;
							ULS.SendTraceTag(2450051u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, "ExecuteDiscoveryQuery: Query to Mailbox with Id [{0}], IsArchive [{1}] failed with error code [{2}] and error message [{3}]", val7.Mailbox, val7.IsArchive, val7.ErrorCode, val7.ErrorMessage);
						}
					}
				}
				resultTable = new ResultTable(dataTable, ResultType.RelevantResults, dataTable.Rows.Count, (int)num, isTotalRowsExact: false, -1);
				resultTable.Properties["Discovery_TotalItemCount"] = num;
				resultTable.Properties["Discovery_TotalItemSize"] = num2;
				foreach (KeyValuePair<string, object> item in dictionary)
				{
					resultTable.Properties[item.Key] = item.Value;
				}
				if (ex != null)
				{
					resultTable.Error = ex;
				}
				resultTable2 = new ResultTable(dataTable2, ResultType.RefinementResults, dataTable2.Rows.Count, dataTable2.Rows.Count, isTotalRowsExact: false, -1);
				resultTableCollection.Add(resultTable);
				resultTableCollection.Add(resultTable2);
				resultTableCollection.Properties["Discovery_TotalItemCount"] = num;
				resultTableCollection.Properties["Discovery_TotalItemSize"] = num2;
				continue;
			}
			ULS.SendTraceTag(2450052u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, "Exchange query response returned error -- {0}", ((ServiceResponse)val3).ErrorMessage);
			throw new SPException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.Discovery_ErrorHoldIdNotSame), new object[1] { ((ServiceResponse)val3).ErrorMessage }));
		}
		return resultTableCollection;
	}

	public DiscoverySource[] ValidateSources(Guid partitionId, string filter, Dictionary<string, string> federationSettings)
	{
		//IL_019e: Expected O, but got Unknown
		//IL_01de: Expected O, but got Unknown
		//IL_0218: Unknown result type (might be due to invalid IL or missing references)
		//IL_021e: Invalid comparison between Unknown and I4
		//IL_00a5: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ee: Unknown result type (might be due to invalid IL or missing references)
		//IL_00f4: Invalid comparison between Unknown and I4
		//IL_0168: Unknown result type (might be due to invalid IL or missing references)
		//IL_011d: Unknown result type (might be due to invalid IL or missing references)
		List<DiscoverySource> list = new List<DiscoverySource>();
		ExchangeSettings exchangeSettings = new ExchangeSettings(federationSettings);
		ExchangeService exchangeService = GetExchangeService(exchangeSettings, setCredentials: true, "MailboxSearch", "MailboxSearch");
		bool result = false;
		if (federationSettings != null && federationSettings.ContainsKey("ExpandDl") && !bool.TryParse(federationSettings["ExpandDl"], out result))
		{
			result = false;
		}
		try
		{
			GetSearchableMailboxesResponse val = null;
			using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}", new object[2] { "GetSearchableMailboxes", exchangeService.Url })))
			{
				val = exchangeService.GetSearchableMailboxes(filter, result);
				LogCorrelationInfo((ExchangeServiceBase)(object)exchangeService);
				LogExchangeResponseInfo(exchangeService);
			}
			if ((int)((ServiceResponse)val).ErrorCode == 0)
			{
				SearchableMailbox[] searchableMailboxes = val.SearchableMailboxes;
				foreach (SearchableMailbox exchangeObject in searchableMailboxes)
				{
					DiscoverySource discoverySources = GetDiscoverySources(exchangeObject, exchangeService.Url);
					list.Add(discoverySources);
				}
			}
			else
			{
				if ((int)((ServiceResponse)val).ErrorCode != 1)
				{
					ULS.SendTraceTag(2412935u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, DiscoveryFederationConstants.ExchangeErrorInfo, "GetSearchableMailboxes", ((object)((ServiceResponse)val).ErrorCode).ToString(), ((ServiceResponse)val).ErrorMessage);
					throw new SPException(((ServiceResponse)val).ErrorMessage);
				}
				ULS.SendTraceTag(1336285u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, DiscoveryFederationConstants.ExchangeErrorInfo, "GetSearchableMailboxes", ((object)((ServiceResponse)val).ErrorCode).ToString(), ((ServiceResponse)val).ErrorMessage);
			}
		}
		catch (ServiceRequestException ex)
		{
			ServiceRequestException ex2 = ex;
			ULS.SendTraceTag(1888787u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Unexpected, "SearchServiceApplication::ExchangeAdapter--Exception when calling Exchange API GetSearchableMailboxes: {0}", ((object)ex2).ToString());
			LogInnerException((Exception)(object)ex2);
			LogExchangeResponseInfo(exchangeService);
			throw new ExchangeConnectionException();
		}
		catch (ServiceResponseException ex3)
		{
			ServiceResponseException ex4 = ex3;
			ULS.SendTraceTag(2430598u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, "SearchServiceApplication::ExchangeAdapter--Exception when calling Exchange API GetSearchableMailboxes: {0}", ((object)ex4).ToString());
			LogInnerException((Exception)(object)ex4);
			LogExchangeResponseInfo(exchangeService);
			if ((int)ex4.ErrorCode != 1)
			{
				throw ex4;
			}
		}
		catch (Exception ex5)
		{
			LogInnerException(ex5);
			LogExchangeResponseInfo(exchangeService);
			throw ex5;
		}
		return list.ToArray();
	}

	public DiscoveryActionStatus[] InvokeDiscoveryActions(Guid partitionId, IList<DiscoveryAction> actions, bool userInitiated)
	{
		//IL_03c0: Expected O, but got Unknown
		//IL_01af: Unknown result type (might be due to invalid IL or missing references)
		//IL_01da: Unknown result type (might be due to invalid IL or missing references)
		//IL_0391: Unknown result type (might be due to invalid IL or missing references)
		//IL_0277: Unknown result type (might be due to invalid IL or missing references)
		//IL_02f5: Unknown result type (might be due to invalid IL or missing references)
		if (actions == null || actions.Count == 0)
		{
			return null;
		}
		ExchangeSettings exchangeSettings = new ExchangeSettings(actions[0].PropertyBag);
		ExchangeService exchangeService;
		if (userInitiated)
		{
			exchangeService = GetExchangeService(exchangeSettings, setCredentials: false, "LegalHold", "LegalHold");
			SetCredentials(exchangeService, exchangeSettings);
		}
		else
		{
			exchangeService = GetExchangeService(exchangeSettings, setCredentials: false, null, "LegalHoldApplication");
			SPServiceContext serviceContext = GetServiceContext(partitionId, SPServiceApplicationUtilities.DefaultPartitionId);
			SetCredentials(exchangeService, serviceContext, exchangeSettings);
		}
		GetReturnStatus(actions, out var actionStatus, out var mailboxIdMap);
		string[] array = new string[actions.Count];
		IDictionary<DiscoveryActionType, IList<DiscoveryAction>> bucketedDiscoveryActionsByActionType = GetBucketedDiscoveryActionsByActionType(actions);
		foreach (DiscoveryActionType key in bucketedDiscoveryActionsByActionType.Keys)
		{
			IList<DiscoveryAction> list = bucketedDiscoveryActionsByActionType[key];
			DiscoveryAction discoveryAction = list[0];
			for (int i = 0; i < list.Count; i++)
			{
				array[i] = list[i].ContainerId;
				if (list[i].HoldId != discoveryAction.HoldId)
				{
					throw new SPException(StringResourceManager.GetString(LocStringId.ChildFarmContentSourcesJobDefinition_Title));
				}
			}
			try
			{
				SetHoldOnMailboxesResponse val = null;
				using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}", new object[2] { "SetHoldOnMailboxes", exchangeService.Url })))
				{
					ULS.SendTraceTag(7200778u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "Invoke Discovery Action: {0} for Mailbox Count: {1}", key, array.Count());
					val = ((!IsEWSLanguageCompatible(exchangeService)) ? exchangeService.SetHoldOnMailboxes(discoveryAction.HoldId.ToString(), Convert(discoveryAction.ActionType), discoveryAction.Query, array) : SetHoldOnMailboxesWithLanguage(exchangeService, array, discoveryAction));
					LogCorrelationInfo((ExchangeServiceBase)(object)exchangeService);
				}
				if ((int)((ServiceResponse)val).ErrorCode == 0)
				{
					ULS.SendTraceTag(7200779u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "Service Invoked with no errors");
					if (val.HoldResult != null && val.HoldResult.Statuses != null && val.HoldResult.Statuses.Length > 0)
					{
						LogExchangeResponseInfo(exchangeService);
						MailboxHoldStatus[] statuses = val.HoldResult.Statuses;
						foreach (MailboxHoldStatus val2 in statuses)
						{
							if (mailboxIdMap.ContainsKey(val2.Mailbox))
							{
								int num = mailboxIdMap[val2.Mailbox];
								actionStatus[num].Status = Convert(val2.Status);
								actionStatus[num].ErrorMessage = val2.AdditionalInfo;
								ULS.SendTraceTag(7200780u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "Response from SetHoldOnMailboxes. ActionId:{0} CaseId:{1} HoldId: {2} Mailbox:{3}, Status:{4}, Error:{5}", actionStatus[num].ActionId, actionStatus[num].CaseId, actionStatus[num].HoldId, val2.Mailbox, val2.Status, val2.AdditionalInfo);
							}
						}
					}
					else
					{
						ULS.SendTraceTag(1336286u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, DiscoveryFederationConstants.ErrorNullResultFromExchange, "InvokeDiscoveryActions");
						LogExchangeResponseInfo(exchangeService);
					}
				}
				else
				{
					SetStatus(actionStatus, DiscoveryStatus.Failed, StringResourceManager.GetString(LocStringId.PeopleSearch_OptionsFirstNameLabel));
					ULS.SendTraceTag(1336287u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, DiscoveryFederationConstants.ExchangeErrorInfo, "InvokeDiscoveryActions", ((object)((ServiceResponse)val).ErrorCode).ToString(), ((ServiceResponse)val).ErrorMessage);
					LogExchangeResponseInfo(exchangeService);
				}
			}
			catch (ServiceRequestException ex)
			{
				ServiceRequestException ex2 = ex;
				ULS.SendTraceTag(1713091u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, DiscoveryFederationConstants.ErrorServiceRequestExceptionFromExchange, "InvokeDiscoveryActions", ((Exception)(object)ex2).Message, ((Exception)(object)ex2).StackTrace);
				LogInnerException((Exception)(object)ex2);
				LogExchangeResponseInfo(exchangeService);
				throw new ExchangeConnectionException();
			}
			catch (Exception ex3)
			{
				SetStatus(actionStatus, DiscoveryStatus.Failed, StringResourceManager.GetString(LocStringId.ChildFarmContentSourcesJobDefinition_Description));
				ULS.SendTraceTag(1336288u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Unexpected, "SearchServiceApplication::ExchangeAdapter--Exception when calling Exchange API SetHoldOnMailboxes: {0}", ex3.ToString());
				LogInnerException(ex3);
				LogExchangeResponseInfo(exchangeService);
			}
		}
		return actionStatus;
	}

	public DiscoveryActionStatus[] GetAllStatus(Guid partitionId, IList<DiscoveryAction> actions)
	{
		//IL_012d: Expected O, but got Unknown
		//IL_0188: Unknown result type (might be due to invalid IL or missing references)
		//IL_03e5: Unknown result type (might be due to invalid IL or missing references)
		//IL_03ef: Invalid comparison between Unknown and I4
		//IL_04f4: Unknown result type (might be due to invalid IL or missing references)
		//IL_0280: Unknown result type (might be due to invalid IL or missing references)
		//IL_036d: Unknown result type (might be due to invalid IL or missing references)
		if (actions == null || actions.Count == 0)
		{
			return null;
		}
		ExchangeService val = null;
		ULS.SendTraceTag(7200781u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "GetAllStatus for Action Count: {0}", actions.Count);
		GetReturnStatusForGetAllStatus(actions, out var actionStatus, out var partitionIdBuckets, out var actionBuckets);
		try
		{
			foreach (Guid key in partitionIdBuckets.Keys)
			{
				DiscoveryAction discoveryAction = actionBuckets[key];
				ExchangeSettings exchangeSettings = new ExchangeSettings(discoveryAction.PropertyBag);
				val = GetExchangeService(exchangeSettings, setCredentials: false, null, "LegalHoldApplication");
				SPServiceContext serviceContext = GetServiceContext(key, SPServiceApplicationUtilities.DefaultPartitionId);
				SetCredentials(val, serviceContext, exchangeSettings);
				foreach (Guid item in partitionIdBuckets[key])
				{
					GetHoldOnMailboxesResponse val2 = null;
					try
					{
						using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}", new object[2] { "GetHoldOnMailboxes", val.Url })))
						{
							val2 = val.GetHoldOnMailboxes(item.ToString());
							LogCorrelationInfo((ExchangeServiceBase)(object)val);
							LogExchangeResponseInfo(val);
						}
					}
					catch (ServiceRequestException ex)
					{
						ServiceRequestException ex2 = ex;
						ULS.SendTraceTag(1713092u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.High, DiscoveryFederationConstants.ErrorServiceRequestExceptionFromExchange, "GetAllStatus", ((Exception)(object)ex2).Message, ((Exception)(object)ex2).StackTrace);
						LogInnerException((Exception)(object)ex2);
						LogExchangeResponseInfo(val);
						throw new ExchangeConnectionException();
					}
					if (val2 != null)
					{
						if ((int)((ServiceResponse)val2).ErrorCode == 0)
						{
							if (val2.HoldResult != null)
							{
								for (int i = 0; i < actionStatus.Length; i++)
								{
									if (actions[i].HoldId == item)
									{
										if (actions[i].ActionType == DiscoveryActionType.CreateHold)
										{
											actionStatus[i].Status = DiscoveryStatus.Failed;
										}
										else
										{
											actionStatus[i].Status = DiscoveryStatus.NotOnHold;
										}
										actionStatus[i].ErrorMessage = string.Empty;
									}
								}
								if (val2.HoldResult.Statuses == null || val2.HoldResult.Statuses.Length <= 0)
								{
									continue;
								}
								MailboxHoldStatus[] statuses = val2.HoldResult.Statuses;
								foreach (MailboxHoldStatus val3 in statuses)
								{
									for (int k = 0; k < actions.Count; k++)
									{
										if (actions[k].HoldId == item && actions[k].ContainerId == val3.Mailbox)
										{
											actionStatus[k].Status = Convert(val3.Status);
											actionStatus[k].ErrorMessage = val3.AdditionalInfo;
											if (actions[k].ActionType == DiscoveryActionType.CreateHold && actionStatus[k].Status == DiscoveryStatus.NotOnHold)
											{
												actionStatus[k].Status = DiscoveryStatus.Failed;
											}
											else if (actions[k].ActionType == DiscoveryActionType.ReleaseHold && actionStatus[k].Status != DiscoveryStatus.NotOnHold)
											{
												actionStatus[k].Status = DiscoveryStatus.Failed;
											}
											ULS.SendTraceTag(7200782u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "Response from GetAllStatus. ActionId: {0} HoldId: {1} CaseId: {2} ActionType: {3} Mailbox:{4}, Status:{5}, Error:{6}", actions[k].ActionId, actions[k].HoldId, actions[k].CaseId, actions[k].ActionType, val3.Mailbox, val3.Status, val3.AdditionalInfo);
											break;
										}
									}
								}
							}
							else
							{
								ULS.SendTraceTag(1336289u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, DiscoveryFederationConstants.ErrorNullResultFromExchange, "GetAllStatus");
							}
						}
						else if ((int)((ServiceResponse)val2).ErrorCode == 260)
						{
							ULS.SendTraceTag(7200783u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "GetAllStatus got ErrorMailboxHoldNotFound response");
							for (int l = 0; l < actionStatus.Length; l++)
							{
								if (actions[l].HoldId == item)
								{
									if (actions[l].ActionType == DiscoveryActionType.CreateHold)
									{
										actionStatus[l].Status = DiscoveryStatus.Failed;
									}
									else
									{
										actionStatus[l].Status = DiscoveryStatus.NotOnHold;
									}
									actionStatus[l].ErrorMessage = string.Empty;
									ULS.SendTraceTag(7200784u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "GetAllStatus got ErrorMailboxHoldNotFound response. HoldId: {0} ActionType: {1} Mailbox:{2}", actions[l].HoldId, actions[l].ActionType, actions[l].ContainerId);
								}
							}
						}
						else
						{
							ULS.SendTraceTag(1336290u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, DiscoveryFederationConstants.ExchangeErrorInfo, "GetAllStatus", ((object)((ServiceResponse)val2).ErrorCode).ToString(), ((ServiceResponse)val2).ErrorMessage);
						}
					}
					else
					{
						ULS.SendTraceTag(1336291u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, DiscoveryFederationConstants.ErrorNoResultFromExchange, "GetAllStatus");
					}
				}
			}
		}
		catch (Exception ex3)
		{
			SetStatus(actionStatus, DiscoveryStatus.Failed, StringResourceManager.GetString(LocStringId.ChildFarmContentSourcesJobDefinition_Description));
			ULS.SendTraceTag(1336320u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Unexpected, "SearchServiceApplication::ExchangeAdapter--Exception when calling Exchange API GetHoldOnMailboxes: {0}", ex3.ToString());
			LogInnerException(ex3);
			LogExchangeResponseInfo(val);
		}
		return actionStatus;
	}

	public void ClearDiscoveryActions(Guid partitionId, IList<Guid> actionIds)
	{
	}

	public void ClearOldDiscoveryActions()
	{
	}

	public string GetEWSEndPoint(string domain)
	{
		//IL_0000: Unknown result type (might be due to invalid IL or missing references)
		//IL_0006: Expected O, but got Unknown
		AutodiscoverService val = new AutodiscoverService();
		((ExchangeServiceBase)val).TraceEnabled = true;
		((ExchangeServiceBase)val).TraceFlags = (TraceFlags)long.MaxValue;
		((ExchangeServiceBase)val).TraceListener = (ITraceListener)(object)new AutodiscoverTraceListener();
		GetDomainSettingsResponse val2 = null;
		string result = null;
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}", new object[2]
		{
			"GetDomainSettings",
			string.Empty
		})))
		{
			ExchangeVersion? val3 = (ExchangeVersion)2;
			DomainSettingName[] array = (DomainSettingName[])(object)new DomainSettingName[1];
			val2 = val.GetDomainSettings(domain, val3, array);
		}
		if (val2 == null)
		{
			ULS.SendTraceTag(1898052u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, "SearchServiceApplication::ExchangeAdapter-- GetDomainSettings in AutoDiscover services returned null.");
			throw new NullReferenceException("GetDomainSettings in AutoDiscover services returned null");
		}
		if (val2.Settings.ContainsKey((DomainSettingName)0))
		{
			result = val2.Settings[(DomainSettingName)0].ToString();
		}
		else
		{
			ULS.SendTraceTag(2148043u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ExchangeAdapter:GetEWSEndPoint -- No EWS endpoint was found for domain {0}. Returning NULL.", domain);
		}
		return result;
	}

	public Dictionary<string, long> GetNonIndexableItemStatistics(string[] mailboxes, Dictionary<string, string> federationSettings)
	{
		//IL_0145: Expected O, but got Unknown
		//IL_0076: Unknown result type (might be due to invalid IL or missing references)
		//IL_007c: Invalid comparison between Unknown and I4
		//IL_0114: Unknown result type (might be due to invalid IL or missing references)
		Dictionary<string, long> dictionary = new Dictionary<string, long>();
		GetNonIndexableItemStatisticsResponse val = null;
		ExchangeSettings exchangeSettings = new ExchangeSettings(federationSettings);
		ExchangeService exchangeService = GetExchangeService(exchangeSettings, setCredentials: true, "MailboxSearch", "MailboxSearch");
		try
		{
			using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "ExchangeAdapter: Call Exchange API {0} at EWS URL {1}", new object[2] { "GetNonIndexableItemStatistics", exchangeService.Url })))
			{
				val = exchangeService.GetNonIndexableItemStatistics(mailboxes);
				LogCorrelationInfo((ExchangeServiceBase)(object)exchangeService);
			}
			if (val != null && (int)((ServiceResponse)val).Result != 2)
			{
				List<NonIndexableItemStatistic> nonIndexableStatistics = val.NonIndexableStatistics;
				{
					foreach (NonIndexableItemStatistic item in nonIndexableStatistics)
					{
						dictionary.Add(item.Mailbox, item.ItemCount);
					}
					return dictionary;
				}
			}
			if (val == null)
			{
				ULS.SendTraceTag(2148044u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetNonIndexableItemStatistics: Response object is null.");
				throw new SPException("Response is null");
			}
			ULS.SendTraceTag(2148045u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, DiscoveryFederationConstants.ExchangeErrorInfo, "GetNonIndexableItemStatistics", ((object)((ServiceResponse)val).ErrorCode).ToString(), ((ServiceResponse)val).ErrorMessage);
			throw new SPException(((ServiceResponse)val).ErrorMessage);
		}
		catch (ServiceRequestException ex)
		{
			ServiceRequestException ex2 = ex;
			ULS.SendTraceTag(2487250u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Unexpected, "SearchServiceApplication::ExchangeAdapter--Exception when calling Exchange API GetNonIndexableItemStatistics: {0}", ((object)ex2).ToString());
			LogInnerException((Exception)(object)ex2);
			LogExchangeResponseInfo(exchangeService);
			throw new ExchangeConnectionException();
		}
		catch (Exception ex3)
		{
			LogInnerException(ex3);
			LogExchangeResponseInfo(exchangeService);
			throw;
		}
	}

	public AutodiscoverResponse Autodiscover(IEnumerable<AutodiscoverSetting> request, string emailAddress, ExchangeSettings exchangeSettings)
	{
		AutodiscoverHelper autodiscoverHelper = new AutodiscoverHelper();
		return autodiscoverHelper.Autodiscover(request, emailAddress, exchangeSettings);
	}

	public SendMailMessageResponse SendMailMessage(Guid partitionId, ExchangeSettings exchangeSettings, MailMessage message, bool userInitiated, SPIdentityContext identityContext, bool doNotSaveCopy, bool useMailboxAsFrom)
	{
		//IL_019f: Expected O, but got Unknown
		//IL_0224: Expected O, but got Unknown
		//IL_024a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0271: Unknown result type (might be due to invalid IL or missing references)
		//IL_027b: Invalid comparison between Unknown and I4
		SendMailMessageResponse sendMailMessageResponse = new SendMailMessageResponse();
		sendMailMessageResponse.ResponseCode = SendMailMessageResponseCode.ErrorUnknown;
		SendMailMessageResponse sendMailMessageResponse2 = sendMailMessageResponse;
		using (new SPMonitoredScope("SendMailMessage"))
		{
			if (message == null)
			{
				string output = "Mail message expected";
				ULS.SendTraceTag(6137540u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, output);
				sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.ErrorMessageNull;
			}
			else if (message.To.Count == 0 && message.CC.Count == 0 && message.Bcc.Count == 0)
			{
				string output2 = "No recipients";
				ULS.SendTraceTag(6137541u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, output2);
				sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.ErrorNoRecipients;
			}
			else if (exchangeSettings == null || string.IsNullOrEmpty(exchangeSettings.UserEmail))
			{
				string output3 = "Sender email address expected";
				ULS.SendTraceTag(7635417u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, output3);
				sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.ErrorNoSender;
			}
			else
			{
				ExchangeService exchangeService;
				if (userInitiated)
				{
					exchangeService = GetExchangeService(exchangeSettings, setCredentials: true, null, null, identityContext);
				}
				else
				{
					exchangeService = GetExchangeService(exchangeSettings, setCredentials: false);
					SPServiceContext serviceContext = GetServiceContext(partitionId, SPServiceApplicationUtilities.DefaultPartitionId);
					SetCredentials(exchangeService, serviceContext, exchangeSettings);
				}
				((ExchangeServiceBase)exchangeService).Timeout = Timeout;
				EmailMessage val = CreateEmailMessageFromMailMessage(exchangeService, message, exchangeSettings, useMailboxAsFrom);
				try
				{
					string text = "emailMessage.SendAndSaveCopy()";
					if (doNotSaveCopy)
					{
						text = "emailMessage.Send()";
					}
					ULS.SendTraceTag(6137542u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "Calling {0}", text);
					if (doNotSaveCopy)
					{
						val.Send();
					}
					else
					{
						val.SendAndSaveCopy();
					}
					ULS.SendTraceTag(6137543u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "Succeeded calling {0}", text);
					LogCorrelationInfo((ExchangeServiceBase)(object)exchangeService);
					sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.NoError;
				}
				catch (ServiceRequestException ex)
				{
					ServiceRequestException ex2 = (ServiceRequestException)(object)(sendMailMessageResponse2.InnerException = (Exception)ex);
					ULS.SendExceptionTag(6625154u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, (Exception)(object)ex2, "Failed sending mail; caught ServiceRequestException.");
					LogInnerException((Exception)(object)ex2);
					LogExchangeResponseInfo(exchangeService);
					if (((Exception)(object)ex2).InnerException is WebException ex4)
					{
						if (ex4.Status == WebExceptionStatus.NameResolutionFailure)
						{
							sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.ErrorHttpNotFound;
						}
						else if (ex4.Response is HttpWebResponse { StatusCode: HttpStatusCode.NotFound })
						{
							sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.ErrorHttpNotFound;
						}
					}
				}
				catch (ServiceResponseException ex5)
				{
					ServiceResponseException ex6 = (ServiceResponseException)(object)(sendMailMessageResponse2.InnerException = (Exception)ex5);
					ULS.SendExceptionTag(6137544u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, (Exception)(object)ex6, "Failed sending mail; caught ServiceResponseException.  Error code: {0}", ((object)ex6.ErrorCode).ToString());
					LogInnerException((Exception)(object)ex6);
					LogExchangeResponseInfo(exchangeService);
					if ((int)ex6.ErrorCode == 304)
					{
						sendMailMessageResponse2.ResponseCode = SendMailMessageResponseCode.ErrorNonExistentMailbox;
					}
				}
				catch (Exception ex8)
				{
					Exception ex9 = (sendMailMessageResponse2.InnerException = ex8);
					ULS.SendExceptionTag(6137545u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex9, "Failed sending mail; caught Exception.");
					LogInnerException(ex9);
					LogExchangeResponseInfo(exchangeService);
				}
			}
		}
		ULS.SendTraceTag(6625155u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "ResponseCode to be returned: {0}", sendMailMessageResponse2.ResponseCode);
		return sendMailMessageResponse2;
	}

	internal static SPServiceContext GetServiceContext(Guid subGuid, Guid defaultGuid)
	{
		SPSiteSubscriptionIdentifier siteSubscriptionId = SPSiteSubscriptionIdentifier.Default;
		if (subGuid != defaultGuid)
		{
			siteSubscriptionId = new SPSiteSubscriptionIdentifier(subGuid);
		}
		return SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, siteSubscriptionId);
	}

	internal Uri GetEwsUrl(string email, ExchangeSettings exchangeSettings)
	{
		Uri uri = null;
		AutodiscoverResponse autodiscoverResponse = Autodiscover(new AutodiscoverSetting[1] { AutodiscoverSetting.ExchangeWebServicesUrl }, email, exchangeSettings);
		if (autodiscoverResponse.Error == AutodiscoverError.NoError)
		{
			uri = autodiscoverResponse.Urls[AutodiscoverSetting.ExchangeWebServicesUrl];
		}
		if (uri != null)
		{
			ULS.SendTraceTag(2487251u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "EWS Url: {0}.", uri.ToString());
		}
		else
		{
			ULS.SendTraceTag(2487252u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, "Failed to get EWS Url.");
		}
		return uri;
	}

	internal static Dictionary<string, AlternateId> ConvertIds(FindItemsResults<Item> results, string mailbox, Func<IEnumerable<AlternateId>, IdFormat, ServiceResponseCollection<ConvertIdResponse>> convertionService)
	{
		Dictionary<string, AlternateId> dictionary = new Dictionary<string, AlternateId>();
		List<AlternateId> list = ((IEnumerable<Item>)results).Where((Item result) => result is EmailMessage).Select(delegate(Item result)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			AlternateId val3 = new AlternateId();
			((AlternateIdBase)val3).Format = (IdFormat)1;
			val3.Mailbox = mailbox;
			val3.UniqueId = ((object)result.Id).ToString();
			return val3;
		}).ToList();
		ServiceResponseCollection<ConvertIdResponse> val;
		using (new SPMonitoredScope("ExecuteInboxQuery-ConvertIds"))
		{
			try
			{
				val = convertionService(list, (IdFormat)5);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4023520u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, "ExchangeAdapter: convertion of EWS ids failed with: {0} {1}", ex.Message, ex.StackTrace);
				throw;
			}
		}
		List<AlternateId>.Enumerator enumerator = list.GetEnumerator();
		IEnumerator<ConvertIdResponse> enumerator2 = val.GetEnumerator();
		ULS.SendTraceTag(4023522u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "ExchangeAdapter: Tried to convert: {0} ids, received: {1} ids", list.Count, val.Count);
		if (list.Count != val.Count)
		{
			ULS.SendTraceTag(4023523u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, "ExchangeAdapter: The number of ids returned was unexpected. Not able to convert EWS IDs.");
			return null;
		}
		while (enumerator.MoveNext() && enumerator2.MoveNext())
		{
			AlternateIdBase convertedId = enumerator2.Current.ConvertedId;
			AlternateId val2 = (AlternateId)(object)((convertedId is AlternateId) ? convertedId : null);
			if (val2 != null)
			{
				dictionary[enumerator.Current.UniqueId] = val2;
				continue;
			}
			ULS.SendTraceTag(4023552u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "ExchangeAdapter: Cannot create OWA link. Unexpected response type from EWS.ConvertIds. Expected AlternateId - got {0}", ((object)enumerator2.Current).GetType());
		}
		return dictionary;
	}

	internal static string GetUserAgentString(ExchangeSettings exchangeSettings)
	{
		string text = $"SharePoint/{SPFarm.Local.BuildVersion.ToString()}";
		if (!string.IsNullOrEmpty(exchangeSettings.UserAgent))
		{
			text = text + "/" + exchangeSettings.UserAgent;
		}
		return text;
	}

	private static void SetTcpKeepAlive(Uri url, IWebProxy proxy)
	{
		Exception ex = null;
		try
		{
			ServicePoint servicePoint = ServicePointManager.FindServicePoint(url, proxy);
			servicePoint.SetTcpKeepAlive(enabled: true, 30000, 5000);
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "ExchangeAdapter:SetTcpKeepAlive - ServicePointUrl: {0}, KeepAliveTime: {1}, KeepAliveInterval: {2}", servicePoint.Address, 30000, 5000);
		}
		catch (UriFormatException ex2)
		{
			ex = ex2;
		}
		catch (InvalidOperationException ex3)
		{
			ex = ex3;
		}
		finally
		{
			if (ex != null)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Unexpected, "ExchangeAdapter:SetTcpKeepAlive - Exception occurred, {0}", ex);
			}
		}
	}

	private ExchangeService GetExchangeService(ExchangeSettings exchangeSettings, bool setCredentials, string userRole = null, string applicationRole = null, SPIdentityContext identityContext = null)
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_0007: Expected O, but got Unknown
		//IL_00a4: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ae: Expected O, but got Unknown
		ExchangeService val = new ExchangeService((ExchangeVersion)4);
		((ExchangeServiceBase)val).UserAgent = GetUserAgentString(exchangeSettings);
		if (!string.IsNullOrEmpty(exchangeSettings.EwsUrl))
		{
			val.Url = new Uri(exchangeSettings.EwsUrl);
		}
		((ExchangeServiceBase)val).HttpHeaders.Add(HttpRequestHeader.Authorization.ToString(), "Bearer");
		ULS.SendTraceTag(1888786u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Exchange Service Created with EWS URL {0}", val.Url);
		if (setCredentials)
		{
			if (identityContext != null)
			{
				SetCredentials(val, exchangeSettings, identityContext);
			}
			else
			{
				SetCredentials(val, exchangeSettings);
			}
		}
		if (!string.IsNullOrEmpty(applicationRole) || !string.IsNullOrEmpty(userRole))
		{
			val.ManagementRoles = new ManagementRoles(userRole, applicationRole);
		}
		((ExchangeServiceBase)val).ClientRequestId = ULS.CorrelationGet().ToString();
		((ExchangeServiceBase)val).ReturnClientRequestId = true;
		return val;
	}

	private static string GetRealm(SPServiceContext context, DiscoveryAction action)
	{
		if (action.PropertyBag != null && action.PropertyBag.ContainsKey(DiscoveryFederationConstants.TargetRealm))
		{
			string text = action.PropertyBag[DiscoveryFederationConstants.TargetRealm];
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
		}
		return null;
	}

	private void SetCredentials(ExchangeService exchangeService, ExchangeSettings exchangeSettings)
	{
		SetCredentials(exchangeService, exchangeSettings, SPIdentityContext.Current);
	}

	private void SetCredentials(ExchangeService exchangeService, ExchangeSettings exchangeSettings, SPIdentityContext identityContext)
	{
		//IL_0037: Unknown result type (might be due to invalid IL or missing references)
		//IL_0041: Expected O, but got Unknown
		ULS.SendTraceTag(1679710u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "SearchServiceApplication::ExchangeAdapter::SetCredentials; Realm = {0}", exchangeSettings.Realm);
		SPOAuth2BearerCredentials sPOAuth2BearerCredentials = SPOAuth2BearerCredentials.Create(identityContext, null, exchangeSettings.Realm);
		((ExchangeServiceBase)exchangeService).Credentials = (ExchangeCredentials)new OAuthCredentials((ICredentials)sPOAuth2BearerCredentials);
	}

	internal void SetCredentials(ExchangeService exchangeService, SPServiceContext serviceContext, ExchangeSettings exchangeSettings)
	{
		using (new SPServiceContextScope(serviceContext))
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SetCredentials(exchangeService, exchangeSettings);
			});
		}
	}

	private bool RemoteCertificateValidationCallback(object sender, X509Certificate certificate, X509Chain chain, SslPolicyErrors sslPolicyErrors)
	{
		return true;
	}

	private DiscoverySource GetDiscoverySources(SearchableMailbox exchangeObject, Uri ewsEndPoint)
	{
		DiscoverySource discoverySource = new DiscoverySource();
		discoverySource.ContainerId = exchangeObject.ReferenceId;
		discoverySource.DisplayName = exchangeObject.DisplayName;
		discoverySource.PropertyBag[DiscoveryFederationConstants.IsMembershipGroup] = exchangeObject.IsMembershipGroup;
		discoverySource.PropertyBag[DiscoveryFederationConstants.PrimarySmtpAddress] = exchangeObject.SmtpAddress;
		discoverySource.PropertyBag[DiscoveryFederationConstants.ExternalEndPointUrl] = ewsEndPoint.AbsoluteUri;
		return discoverySource;
	}

	private static IDictionary<DiscoveryActionType, IList<DiscoveryAction>> GetBucketedDiscoveryActionsByActionType(IList<DiscoveryAction> actions)
	{
		Dictionary<DiscoveryActionType, IList<DiscoveryAction>> dictionary = new Dictionary<DiscoveryActionType, IList<DiscoveryAction>>();
		foreach (DiscoveryAction action in actions)
		{
			if (!dictionary.ContainsKey(action.ActionType))
			{
				dictionary.Add(action.ActionType, new List<DiscoveryAction>());
			}
			dictionary[action.ActionType].Add(action);
		}
		return dictionary;
	}

	private static HoldAction Convert(DiscoveryActionType actionType)
	{
		return (HoldAction)(actionType switch
		{
			DiscoveryActionType.CreateHold => 0, 
			DiscoveryActionType.ReleaseHold => 2, 
			_ => 1, 
		});
	}

	private static DiscoveryStatus Convert(HoldStatus status)
	{
		//IL_0000: Unknown result type (might be due to invalid IL or missing references)
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_0002: Unknown result type (might be due to invalid IL or missing references)
		//IL_001c: Expected I4, but got Unknown
		return (int)status switch
		{
			4 => DiscoveryStatus.Failed, 
			0 => DiscoveryStatus.NotOnHold, 
			2 => DiscoveryStatus.OnHold, 
			3 => DiscoveryStatus.PartiallyOnHold, 
			1 => DiscoveryStatus.InProgress, 
			_ => DiscoveryStatus.Failed, 
		};
	}

	private static void GetReturnStatus(IList<DiscoveryAction> actions, out DiscoveryActionStatus[] actionStatus, out Dictionary<string, int> mailboxIdMap)
	{
		string errorMsg = StringResourceManager.GetString(LocStringId.PeopleSearch_OptionsLastNameLabel);
		actionStatus = new DiscoveryActionStatus[actions.Count];
		mailboxIdMap = new Dictionary<string, int>();
		for (int i = 0; i < actions.Count; i++)
		{
			actionStatus[i] = DiscoveryActionStatus.FromDiscoveryAction(actions[i], DiscoveryStatus.Failed, errorMsg);
			if (!mailboxIdMap.ContainsKey(actions[i].ContainerId))
			{
				mailboxIdMap.Add(actions[i].ContainerId, i);
				continue;
			}
			throw new SPException(StringResourceManager.GetString(LocStringId.PeopleSearchResults_ShowSortDropdown));
		}
	}

	private static void GetReturnStatusForGetAllStatus(IList<DiscoveryAction> actions, out DiscoveryActionStatus[] actionStatus, out Dictionary<Guid, List<Guid>> partitionIdBuckets, out Dictionary<Guid, DiscoveryAction> actionBuckets)
	{
		string errorMsg = StringResourceManager.GetString(LocStringId.PeopleSearch_OptionsLastNameLabel);
		partitionIdBuckets = new Dictionary<Guid, List<Guid>>();
		actionBuckets = new Dictionary<Guid, DiscoveryAction>();
		actionStatus = new DiscoveryActionStatus[actions.Count];
		for (int i = 0; i < actions.Count; i++)
		{
			actionStatus[i] = DiscoveryActionStatus.FromDiscoveryAction(actions[i], DiscoveryStatus.Failed, errorMsg);
			Guid partitionId = actions[i].PartitionId;
			Guid holdId = actions[i].HoldId;
			if (!partitionIdBuckets.ContainsKey(partitionId))
			{
				partitionIdBuckets[partitionId] = new List<Guid>();
				actionBuckets[partitionId] = actions[i];
			}
			if (!partitionIdBuckets[partitionId].Contains(holdId))
			{
				partitionIdBuckets[partitionId].Add(holdId);
			}
		}
	}

	private static void SetStatus(DiscoveryActionStatus[] actionStatuses, DiscoveryStatus status, string errorMessage)
	{
		foreach (DiscoveryActionStatus discoveryActionStatus in actionStatuses)
		{
			discoveryActionStatus.Status = status;
			if (!string.IsNullOrEmpty(errorMessage))
			{
				discoveryActionStatus.ErrorMessage = errorMessage;
			}
		}
	}

	private static DataTable CreateDataTable()
	{
		DataTable dataTable = new DataTable("ExchangeResults");
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("BccRecipients", typeof(string[]));
		dataTable.Columns.Add("CcRecipients", typeof(string[]));
		dataTable.Columns.Add("CreatedTime", typeof(DateTime));
		dataTable.Columns.Add("HasAttachment", typeof(bool));
		dataTable.Columns.Add("Id", typeof(string));
		dataTable.Columns.Add("Importance", typeof(string));
		dataTable.Columns.Add("OwaLink", typeof(string));
		dataTable.Columns.Add("Preview", typeof(string));
		dataTable.Columns.Add("Read", typeof(bool));
		dataTable.Columns.Add("ReceivedTime", typeof(DateTime));
		dataTable.Columns.Add("Sender", typeof(string));
		dataTable.Columns.Add("SentTime", typeof(DateTime));
		dataTable.Columns.Add("Size", typeof(long));
		dataTable.Columns.Add("Subject", typeof(string));
		dataTable.Columns.Add("ToRecipients", typeof(string[]));
		return dataTable;
	}

	private static DataTable CreateRefinementDataTable()
	{
		DataTable dataTable = new DataTable("ExchangeRefinementResults");
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("RefinerName", typeof(string));
		dataTable.Columns.Add("RefinementName", typeof(string));
		dataTable.Columns.Add("RefinementValue", typeof(string));
		dataTable.Columns.Add("RefinementToken", typeof(string));
		dataTable.Columns.Add("RefinementCount", typeof(long));
		return dataTable;
	}

	private static MailboxQuery BuildExchangeMailboxQuery(DiscoverySearchExchangeQuery exchQuery, ExchangeService exchangeService)
	{
		//IL_005b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0061: Expected O, but got Unknown
		//IL_0095: Unknown result type (might be due to invalid IL or missing references)
		//IL_009b: Expected O, but got Unknown
		MailboxQuery val = null;
		if (exchQuery.SearchAllMailboxes)
		{
			if (!IsEwsMbxSrchExAttributeCompatible(exchangeService))
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Discovery_UnregisterdSourceType));
			}
			val = BuildSearchAllMailboxesQuery(exchQuery);
		}
		else
		{
			string text = string.Empty;
			MailboxSearchScope[] array = (MailboxSearchScope[])(object)new MailboxSearchScope[exchQuery.MailboxIds.Count];
			for (int i = 0; i < exchQuery.MailboxIds.Count; i++)
			{
				array[i] = new MailboxSearchScope(exchQuery.MailboxIds[i], (MailboxSearchLocation)2);
				text = text + exchQuery.MailboxIds[i] + "; ";
			}
			val = new MailboxQuery(exchQuery.Query, array);
			ULS.SendTraceTag(2472018u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "ExchangeAdapter: Executing query : {0} on Exchange mailboxes {1}", exchQuery.Query, text);
		}
		return val;
	}

	private static MailboxQuery BuildSearchAllMailboxesQuery(DiscoverySearchExchangeQuery exchQuery)
	{
		//IL_000f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0015: Expected O, but got Unknown
		//IL_0027: Unknown result type (might be due to invalid IL or missing references)
		//IL_0031: Expected O, but got Unknown
		//IL_0039: Unknown result type (might be due to invalid IL or missing references)
		//IL_003f: Expected O, but got Unknown
		MailboxSearchScope[] array = (MailboxSearchScope[])(object)new MailboxSearchScope[1]
		{
			new MailboxSearchScope(string.Empty, (MailboxSearchLocation)2)
		};
		((List<ExtendedAttribute>)(object)array[0].ExtendedAttributes).Add(new ExtendedAttribute("SearchScopeType", "AllMailboxes"));
		MailboxQuery result = new MailboxQuery(exchQuery.Query, array);
		ULS.SendTraceTag(4330754u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, "ExchangeAdapter: Executing query : {0} on All Exchange mailboxes", exchQuery.Query);
		return result;
	}

	private static void LogExchangeResponseInfo(ExchangeService service)
	{
		if (service == null || ((ExchangeServiceBase)service).HttpResponseHeaders == null)
		{
			return;
		}
		foreach (string key in ((ExchangeServiceBase)service).HttpResponseHeaders.Keys)
		{
			ULS.SendTraceTag(1679712u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, $"SearchServiceApplication::ExchangeAdapter::HTTP Response Header {key} = {((ExchangeServiceBase)service).HttpResponseHeaders[key]}");
		}
	}

	internal static void LogCorrelationInfo(ExchangeServiceBase service)
	{
		if (service != null && service.HttpResponseHeaders != null)
		{
			string value = string.Empty;
			string value2 = string.Empty;
			string value3 = string.Empty;
			service.HttpResponseHeaders.TryGetValue("request-id", out value);
			service.HttpResponseHeaders.TryGetValue("client-request-id", out value3);
			service.HttpResponseHeaders.TryGetValue("x-ms-diagnostics", out value2);
			ULS.SendTraceTag(2188744u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, $"SearchServiceApplication::ExchangeAdapter::SharePoint CorrelationId:{value3}; Exchange Request Id:{value}; Diagnostic Info:{value2}");
		}
	}

	private static void LogInnerException(Exception ex)
	{
		if (ex != null && ex.InnerException != null && ex.InnerException is WebException)
		{
			LogWebException(ex.InnerException as WebException);
		}
	}

	private static void LogWebException(WebException webException)
	{
		if (webException == null)
		{
			return;
		}
		ULS.SendTraceTag(1679713u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, $"SearchServiceApplication::ExchangeAdapter::Exchange Web Exception Status {webException.Status.ToString()}");
		ULS.SendTraceTag(1679714u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, $"SearchServiceApplication::ExchangeAdapter::Exchange Web Exception Message {webException.Message}");
		WebResponse response = webException.Response;
		if (response != null)
		{
			Stream responseStream = response.GetResponseStream();
			if (responseStream != null)
			{
				StreamReader streamReader = new StreamReader(responseStream);
				string arg = streamReader.ReadToEnd();
				ULS.SendTraceTag(1679715u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, $"SearchServiceApplication::ExchangeAdapter::Exchange HTTP Response {arg}");
			}
		}
		if (response is HttpWebResponse httpWebResponse)
		{
			ULS.SendTraceTag(6625156u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, $"SearchServiceApplication::ExchangeAdapter::Exchange HTTP Response Code {httpWebResponse.StatusCode}");
		}
	}

	private static bool IsEWSLanguageCompatible(ExchangeService exchangeService)
	{
		if (exchangeService == null)
		{
			throw new ArgumentNullException("exchangeService");
		}
		if (!isEWSLanguageCompatible.HasValue)
		{
			lock (lockObj)
			{
				if (!isEWSLanguageCompatible.HasValue)
				{
					Assembly assembly = ((object)exchangeService).GetType().Assembly;
					FileVersionInfo versionInfo = FileVersionInfo.GetVersionInfo(assembly.Location);
					isEWSLanguageCompatible = CompareFileVersion("15.00.0545.000", versionInfo.FileVersion) <= 0;
					isEWSLanguageCompatibleTraceString = string.Format(CultureInfo.InvariantCulture, "IsEWSLanguageCompatible: {0} (EWS client version {1})", new object[2] { isEWSLanguageCompatible, versionInfo.FileVersion });
				}
			}
		}
		ULS.SendTraceTag(2884421u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, isEWSLanguageCompatibleTraceString);
		return isEWSLanguageCompatible.Value;
	}

	private static bool IsEwsMbxSrchExAttributeCompatible(ExchangeService exchangeService)
	{
		if (exchangeService == null)
		{
			throw new ArgumentNullException("exchangeService");
		}
		if (!isEwsMbxSrchExAttributeCompatible.HasValue)
		{
			lock (mbxSrchExAttributeLockObj)
			{
				if (!isEwsMbxSrchExAttributeCompatible.HasValue)
				{
					Assembly assembly = ((object)exchangeService).GetType().Assembly;
					FileVersionInfo versionInfo = FileVersionInfo.GetVersionInfo(assembly.Location);
					isEwsMbxSrchExAttributeCompatible = CompareFileVersion("15.00.0795.000", versionInfo.FileVersion) <= 0;
					isEwsMbxSrchExAttributeCompatibleTraceString = string.Format(CultureInfo.InvariantCulture, "isEWSMbxSrchExAttributeCompatibleTraceString: {0} (EWS client version {1})", new object[2] { isEwsMbxSrchExAttributeCompatible, versionInfo.FileVersion });
				}
			}
		}
		ULS.SendTraceTag(4542984u, ULSCat.msoulscat_SEARCH_Discovery, ULSTraceLevel.Medium, isEwsMbxSrchExAttributeCompatibleTraceString);
		return isEwsMbxSrchExAttributeCompatible.Value;
	}

	private static int CompareFileVersion(string versionA, string versionB)
	{
		return string.CompareOrdinal(versionA, versionB);
	}

	private static SetHoldOnMailboxesResponse SetHoldOnMailboxesWithLanguage(ExchangeService exchangeService, string[] mailboxes, DiscoveryAction firstAction)
	{
		//IL_0000: Unknown result type (might be due to invalid IL or missing references)
		//IL_0006: Expected O, but got Unknown
		//IL_000d: Unknown result type (might be due to invalid IL or missing references)
		SetHoldOnMailboxesParameters val = new SetHoldOnMailboxesParameters();
		val.ActionType = Convert(firstAction.ActionType);
		val.HoldId = firstAction.HoldId.ToString();
		val.Query = firstAction.Query;
		val.Mailboxes = mailboxes;
		if (firstAction.PropertyBag.ContainsKey("Locale") && int.TryParse(firstAction.PropertyBag["Locale"], NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
		{
			CultureInfo cultureInfo = new CultureInfo(result);
			val.Language = cultureInfo.Name;
		}
		return exchangeService.SetHoldOnMailboxes(val);
	}

	private static void SetLanguageParameter(SearchMailboxesParameters parameters, string queryLanguage)
	{
		parameters.Language = queryLanguage;
	}

	public bool OpenTeamMailBox(string teamMailBoxId, string webUrl, ExchangeSettings exchangeSettings)
	{
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "Action {0} on team mail box {1} linked with web {2}", new object[3] { "OpenTeamMailBox", teamMailBoxId, webUrl })))
		{
			return SetTeamMailBox(teamMailBoxId, webUrl, (TeamMailboxLifecycleState)0, exchangeSettings, null);
		}
	}

	public bool CloseTeamMailBox(string teamMailBoxId, string webUrl, ExchangeSettings exchangeSettings)
	{
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "Action {0} on team mail box {1} linked with web {2}", new object[3] { "CloseTeamMailBox", teamMailBoxId, webUrl })))
		{
			return SetTeamMailBox(teamMailBoxId, webUrl, (TeamMailboxLifecycleState)1, exchangeSettings, null);
		}
	}

	public bool DeleteTeamMailBox(string teamMailBoxId, string webUrl, ExchangeSettings exchangeSettings)
	{
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "Action {0} on team mail box {1} linked with web {2}", new object[3] { "DeleteTeamMailBox", teamMailBoxId, webUrl })))
		{
			using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DeleteTeamMailBox", TaggingUtilities.ReserveTag(6308052u), TaggingUtilities.ReserveTag(6308053u), TaggingUtilities.ReserveTag(6308054u), SPLogType.Diagnostic);
			return SetTeamMailBox(teamMailBoxId, webUrl, (TeamMailboxLifecycleState)3, exchangeSettings, monitor);
		}
	}

	private static EmailAddress GetEmailAddress(string emailId)
	{
		//IL_0000: Unknown result type (might be due to invalid IL or missing references)
		//IL_0006: Expected O, but got Unknown
		EmailAddress val = new EmailAddress();
		val.Address = emailId;
		val.RoutingType = "SMTP";
		return val;
	}

	private bool SetTeamMailBox(string teamMailBoxId, string webUrl, TeamMailboxLifecycleState state, ExchangeSettings exchangeSettings, SPReliabilityMonitor monitor)
	{
		//IL_00e1: Expected O, but got Unknown
		//IL_010e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0118: Invalid comparison between Unknown and I4
		//IL_0389: Unknown result type (might be due to invalid IL or missing references)
		//IL_0175: Unknown result type (might be due to invalid IL or missing references)
		//IL_017f: Invalid comparison between Unknown and I4
		//IL_0140: Unknown result type (might be due to invalid IL or missing references)
		//IL_01dc: Unknown result type (might be due to invalid IL or missing references)
		//IL_01e6: Invalid comparison between Unknown and I4
		//IL_01a7: Unknown result type (might be due to invalid IL or missing references)
		//IL_007b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0243: Unknown result type (might be due to invalid IL or missing references)
		//IL_024d: Invalid comparison between Unknown and I4
		//IL_020e: Unknown result type (might be due to invalid IL or missing references)
		//IL_00bb: Unknown result type (might be due to invalid IL or missing references)
		//IL_02aa: Unknown result type (might be due to invalid IL or missing references)
		//IL_02b4: Invalid comparison between Unknown and I4
		//IL_0275: Unknown result type (might be due to invalid IL or missing references)
		//IL_032f: Unknown result type (might be due to invalid IL or missing references)
		//IL_02dc: Unknown result type (might be due to invalid IL or missing references)
		bool result = true;
		ExchangeService val = null;
		try
		{
			if (string.IsNullOrEmpty(exchangeSettings.Realm))
			{
				exchangeSettings.Realm = ExchangeUtility.GetRealmFromEmail(teamMailBoxId);
			}
			val = GetExchangeService(exchangeSettings, setCredentials: false, null, "TeamMailboxLifecycleApplication");
			SPServiceContext serviceContext = GetServiceContext(Guid.Parse(exchangeSettings.SiteSubscriptionId), SPServiceApplicationUtilities.DefaultPartitionId);
			SetCredentials(val, serviceContext, exchangeSettings);
			using (new SPServiceContextScope(serviceContext))
			{
				EmailAddress emailAddress = GetEmailAddress(teamMailBoxId);
				val.Url = GetEwsUrl(teamMailBoxId, exchangeSettings);
				Uri uri = new Uri(webUrl);
				val.SetTeamMailbox(emailAddress, uri, state);
				LogCorrelationInfo((ExchangeServiceBase)(object)val);
			}
			ULS.SendTraceTag(1668764u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Successfully set the state of the team mail box {0} linked with the web {1} to be {2}.", teamMailBoxId, webUrl, ((object)state).ToString());
			monitor?.Success();
		}
		catch (ServiceResponseException ex)
		{
			ServiceResponseException ex2 = ex;
			ULS.SendTraceTag(2487253u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "ExchangeAdapter::SetTeamMailBox catches a ServiceResponseException: {0}.", ((object)ex2).ToString());
			if ((int)ex2.ErrorCode == 374)
			{
				ULS.SendTraceTag(1668765u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Failed to set the state of the team mail box {0} linked with the web {1} to be {2}, because the team mail box cannot be found.", teamMailBoxId, webUrl, ((object)state).ToString());
				monitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6308055u), (Exception)(object)ex2);
			}
			else if ((int)ex2.ErrorCode == 376)
			{
				ULS.SendTraceTag(1668766u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Failed to set the state of the team mail box {0} linked with the web {1} to be {2}, because the url validation failed.", teamMailBoxId, webUrl, ((object)state).ToString());
				monitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6308056u), (Exception)(object)ex2);
			}
			else if ((int)ex2.ErrorCode == 377)
			{
				ULS.SendTraceTag(1668767u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Failed to set the state of the team mail box {0} linked with the web {1} to be {2}, because it is not authorized owner.", teamMailBoxId, webUrl, ((object)state).ToString());
				monitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6308057u), (Exception)(object)ex2);
			}
			else if ((int)ex2.ErrorCode == 379)
			{
				ULS.SendTraceTag(1668768u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Successfully set the state of the team mail box {0} linked with the web {1} to be {2}, but failed to send notifications.", teamMailBoxId, webUrl, ((object)state).ToString());
				monitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6308058u), (Exception)(object)ex2);
			}
			else if ((int)ex2.ErrorCode == 375)
			{
				ULS.SendTraceTag(1668770u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Failed to set the state of the team mail box {0} linked with the web {1} to be {2}, because the team mail box is not linked with any webs.", teamMailBoxId, webUrl, ((object)state).ToString());
				monitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6308059u), (Exception)(object)ex2);
			}
			else
			{
				ULS.SendExceptionTag(1668771u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, (Exception)(object)ex2, "Failed to set the state of the team mail box {0} linked with the web {1} to be {2}, because an unknown exception is thrown.", teamMailBoxId, webUrl, ((object)state).ToString());
				result = false;
				monitor?.UnexpectedFailure((Exception)(object)ex2);
			}
			LogInnerException((Exception)(object)ex2);
			LogExchangeResponseInfo(val);
		}
		catch (Exception ex3)
		{
			ULS.SendExceptionTag(1668800u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex3, "Failed to set the state of the team mail box {0} linked with the web {1} to be {2}, because an unknown exception is thrown.", teamMailBoxId, webUrl, ((object)state).ToString());
			result = false;
			LogInnerException(ex3);
			LogExchangeResponseInfo(val);
			monitor?.UnexpectedFailure(ex3);
		}
		return result;
	}

	private static EmailMessage CreateEmailMessageFromMailMessage(ExchangeService exchangeService, MailMessage message, ExchangeSettings exchangeSettings, bool useMailboxAsFrom)
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_0007: Expected O, but got Unknown
		//IL_0043: Unknown result type (might be due to invalid IL or missing references)
		//IL_004d: Expected O, but got Unknown
		//IL_006e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0078: Expected O, but got Unknown
		//IL_00a1: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ab: Expected O, but got Unknown
		//IL_00eb: Unknown result type (might be due to invalid IL or missing references)
		//IL_00f5: Expected O, but got Unknown
		//IL_0138: Unknown result type (might be due to invalid IL or missing references)
		//IL_0142: Expected O, but got Unknown
		//IL_0185: Unknown result type (might be due to invalid IL or missing references)
		//IL_018f: Expected O, but got Unknown
		EmailMessage val = new EmailMessage(exchangeService);
		if (useMailboxAsFrom)
		{
			string userEmail = exchangeSettings.UserEmail;
			ULS.SendTraceTag(7635418u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "useMailboxAsFrom is true; MailMessage.From is being set to {0}.", userEmail);
			val.From = new EmailAddress(message.From.DisplayName, userEmail);
		}
		else if (message.From != null)
		{
			val.From = new EmailAddress(message.From.DisplayName, message.From.Address);
		}
		foreach (MailAddress replyTo in message.ReplyToList)
		{
			val.ReplyTo.Add(new EmailAddress(replyTo.DisplayName, replyTo.Address));
		}
		foreach (MailAddress item in message.To)
		{
			val.ToRecipients.Add(new EmailAddress(item.DisplayName, item.Address));
		}
		foreach (MailAddress item2 in message.CC)
		{
			val.CcRecipients.Add(new EmailAddress(item2.DisplayName, item2.Address));
		}
		foreach (MailAddress item3 in message.Bcc)
		{
			val.BccRecipients.Add(new EmailAddress(item3.DisplayName, item3.Address));
		}
		switch (message.Priority)
		{
		case MailPriority.High:
			((Item)val).Importance = (Importance)2;
			break;
		case MailPriority.Low:
			((Item)val).Importance = (Importance)0;
			break;
		default:
			((Item)val).Importance = (Importance)1;
			break;
		}
		if (!string.IsNullOrEmpty(message.Subject))
		{
			((Item)val).Subject = message.Subject;
		}
		else
		{
			ULS.SendTraceTag(6137546u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "Email message has no subject.");
		}
		foreach (string key in message.Headers.Keys)
		{
			string text2 = message.Headers.Get(key);
			if (text2 != null)
			{
				AddEmailMessageHeader(val, key, text2);
			}
		}
		ProcessMessageBody(val, message);
		foreach (Attachment attachment in message.Attachments)
		{
			AddFileAttachment(val, attachment);
		}
		if (useMailboxAsFrom)
		{
			AddEmailMessageHeader(val, "X-Auto-Response-Suppress", "All");
			AddEmailMessageHeader(val, "Auto-Submitted", "auto-generated");
		}
		return val;
	}

	private static void AddEmailMessageHeader(EmailMessage emailMessage, string headerName, string headerValue)
	{
		//IL_0004: Unknown result type (might be due to invalid IL or missing references)
		//IL_000a: Expected O, but got Unknown
		ExtendedPropertyDefinition val = new ExtendedPropertyDefinition((DefaultExtendedPropertySet)5, headerName, (MapiPropertyType)25);
		((Item)emailMessage).SetExtendedProperty(val, (object)headerValue);
	}

	private static FileAttachment AddFileAttachment(EmailMessage emailMessage, AttachmentBase attachmentDefinition)
	{
		bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU24);
		FileAttachment val = null;
		Stream contentStream = attachmentDefinition.ContentStream;
		string text = ((contentStream != null) ? contentStream.GetType().ToString() : string.Empty);
		bool flag2 = contentStream?.CanRead ?? false;
		string text2 = ((attachmentDefinition.ContentType != null) ? attachmentDefinition.ContentType.ToString() : string.Empty);
		string text3 = ((attachmentDefinition.ContentId != null) ? attachmentDefinition.ContentId.ToString() : string.Empty);
		ULS.SendTraceTag(7723081u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "File attachment definition: content stream = [{0}]; stream can read = [{1}]; content type = [{2}]; contentId = [{3}].", text, flag2, text2, text3);
		if (contentStream == null || attachmentDefinition.ContentType == null || (flag && !flag2))
		{
			ULS.SendTraceTag(6137547u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "File attachment definition is invalid - content stream [streamType = {0}] or content type [{1}] is null or the stream cannot be read [streamCanRead = {2}].", text, text2, flag2);
		}
		else
		{
			string text4 = null;
			if (flag)
			{
				if (attachmentDefinition is Attachment attachment)
				{
					text4 = attachment.Name;
				}
				if (text4 == null)
				{
					text4 = text3;
				}
			}
			if (text4 == null)
			{
				text4 = attachmentDefinition.ContentType.Name;
			}
			Stream stream = contentStream;
			if (flag)
			{
				int num = (int)contentStream.Length;
				byte[] buffer = new byte[num];
				contentStream.Read(buffer, 0, num);
				stream = new MemoryStream(buffer);
			}
			val = ((Item)emailMessage).Attachments.AddFileAttachment(text4, stream);
			((Attachment)val).ContentType = attachmentDefinition.ContentType.MediaType;
			if (attachmentDefinition.ContentId != null)
			{
				((Attachment)val).ContentId = attachmentDefinition.ContentId;
			}
		}
		return val;
	}

	private static void ProcessMessageBody(EmailMessage emailMessage, MailMessage message)
	{
		//IL_00d4: Unknown result type (might be due to invalid IL or missing references)
		//IL_00de: Expected O, but got Unknown
		//IL_017e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0188: Expected O, but got Unknown
		//IL_016b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0175: Expected O, but got Unknown
		bool flag = false;
		foreach (AlternateView alternateView in message.AlternateViews)
		{
			string text = null;
			ContentType contentType = alternateView.ContentType;
			if (contentType != null && string.Equals(contentType.MediaType, "text/html", StringComparison.InvariantCultureIgnoreCase))
			{
				Stream contentStream = alternateView.ContentStream;
				if (contentStream != null && contentStream.CanSeek)
				{
					byte[] array = new byte[contentStream.Length];
					contentStream.Seek(0L, SeekOrigin.Begin);
					contentStream.Read(array, 0, array.Length);
					contentStream.Seek(0L, SeekOrigin.Begin);
					try
					{
						Encoding encoding = Encoding.GetEncoding(contentType.CharSet);
						if (encoding != null)
						{
							text = encoding.GetString(array);
						}
					}
					catch (ArgumentException ex)
					{
						ULS.SendExceptionTag(6137548u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex, "Caught an ArgumentException while attempting to read the message body from an alternate view.");
					}
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				continue;
			}
			flag = true;
			((Item)emailMessage).Body = new MessageBody((BodyType)0, text);
			foreach (LinkedResource linkedResource in alternateView.LinkedResources)
			{
				FileAttachment val = AddFileAttachment(emailMessage, linkedResource);
				if (val != null)
				{
					((Attachment)val).ContentId = linkedResource.ContentId;
					((Attachment)val).IsInline = true;
				}
			}
			break;
		}
		if (!flag && !string.IsNullOrEmpty(message.Body))
		{
			if (message.IsBodyHtml)
			{
				((Item)emailMessage).Body = new MessageBody((BodyType)0, message.Body);
			}
			else
			{
				((Item)emailMessage).Body = new MessageBody((BodyType)1, message.Body);
			}
		}
	}
}
