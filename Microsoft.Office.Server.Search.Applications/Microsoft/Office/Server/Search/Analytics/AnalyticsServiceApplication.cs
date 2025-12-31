using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Security.Permissions;
using Microsoft.Ceres.ContentEngine.Util.Tags;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.Office.Server.Search.Analytics.SpoToOlsUtils;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.Analytics;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class AnalyticsServiceApplication
{
	internal const int DefaultSignalLifeTime = 1;

	internal const int MaxSignalLifeTime = 3;

	internal const int AnalyticsUsageEventBatchSize = 100;

	private SearchServiceApplication app;

	private RawEventStore rawEventStore;

	private AnalyticsReportingApi reportingApi;

	private IDictionary<string, ISignalValidator> SignalValidators = new Dictionary<string, ISignalValidator>
	{
		{
			TagUtils.TagSignalAction,
			new TagSignalValidator()
		},
		{
			TagUtils.FollowSignalAction,
			new FollowSignalValidator()
		}
	};

	public AnalyticsServiceApplication(SearchServiceApplication app)
	{
		if (app == null)
		{
			throw new ArgumentNullException("app");
		}
		this.app = app;
		rawEventStore = new RawEventStore(this.app);
		reportingApi = new AnalyticsReportingApi(this.app);
	}

	public void SendAnalyticsUsageEvents(IList<AnalyticsUsageEvent> entriesList)
	{
		rawEventStore.AddAnalyticsDataBatch(entriesList);
		if (SearchAdminUtils.IsSpo())
		{
			AnalyticsUsageDataToSignalStore.SendSignalsToSignalStore(entriesList, app, 100);
		}
	}

	private void EnforceMaxSignalLifeTime(AnalyticsSignal signal)
	{
		if (signal.Action.ExpireTime > DateTime.UtcNow.AddMonths(3))
		{
			signal.Action.ExpireTime = DateTime.UtcNow.AddMonths(3);
		}
	}

	private void EnforceSignalValues(AnalyticsSignal signal)
	{
		if (signal.Action.UserTime <= DateTime.MinValue.AddMonths(1))
		{
			signal.Action.UserTime = DateTime.UtcNow;
		}
		if (signal.Action.ExpireTime <= DateTime.MinValue.AddMonths(1))
		{
			signal.Action.ExpireTime = signal.Action.UserTime.AddMonths(1);
		}
		EnforceMaxSignalLifeTime(signal);
	}

	private static bool IsValidEmail(string address)
	{
		if (string.IsNullOrEmpty(address))
		{
			return false;
		}
		MailAddress mailAddress = null;
		try
		{
			mailAddress = new MailAddress(address);
		}
		catch (FormatException)
		{
		}
		return mailAddress != null;
	}

	private static void EchoSignalToOls(AnalyticsSignal signal)
	{
		try
		{
			DateTime now = DateTime.Now;
			if (signal == null)
			{
				ULS.SendTraceTag(8938637u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] Signal is null. Signal is therefore not echoed to OLS.");
				return;
			}
			if (signal.Actor == null || signal.Actor.Id == null)
			{
				ULS.SendTraceTag(8938638u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] Signal Actor is null. Signal is therefore not echoed to OLS.");
				return;
			}
			if (signal.Action == null)
			{
				ULS.SendTraceTag(8938639u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] Signal Action is null. Signal is therefore not echoed to OLS.");
				return;
			}
			ULS.SendTraceTag(8938640u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] Echoing signal for TenantId:{0} - Signal Action Type:{1}", signal.Actor.TenantId, signal.Action.ActionType);
			string entitySet;
			IDictionary<string, object> dictionary = SpoSignalToOlsEquivalentMapper.ConvertSignalToActionNodeData(signal, out entitySet);
			if (dictionary == null)
			{
				ULS.SendTraceTag(8938641u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] There is no action node in OLS to support this signal. Signal is therefore not echoed to OLS.");
				return;
			}
			string text = "https://sdfpilot.outlook.com/api/beta/me/" + entitySet + "/";
			ULS.SendTraceTag(8938642u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] URL: {0}", text);
			string data = JsonConvert.SerializeObject(dictionary);
			ULS.SendTraceTag(8938643u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] Created JSON data.");
			DateTime now2 = DateTime.Now;
			string appToken = SpoToOlsAuthentication.GetAppToken(signal.Actor.TenantId);
			ULS.SendTraceTag(8938644u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] Retrieved App token from Azure AD.");
			DateTime now3 = DateTime.Now;
			SPClaimProviderManager local = SPClaimProviderManager.Local;
			if (local != null)
			{
				if (SPClaimProviderManager.IsEncodedClaim(signal.Actor.Id))
				{
					string value = local.DecodeClaim(signal.Actor.Id).Value;
					if (!IsValidEmail(value))
					{
						ULS.SendTraceTag(8938647u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] Username is not in valid email format.");
						return;
					}
					string token = SpoToOlsAuthentication.MintOuterToken(value, string.Empty, "RoamingSettings.ReadWrite Mail.Read", appToken);
					ULS.SendTraceTag(8938648u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] Minted token.");
					DateTime now4 = DateTime.Now;
					HttpStatusCode httpStatusCode = SpoToOlsAuthentication.MakeHttpPostRequest(token, text, data);
					DateTime now5 = DateTime.Now;
					ULS.SendTraceTag(8938649u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] POST result from OLS: HttpStatus:{0} - TotalTime:{1}ms (SignalConversion={2}, AppTokenRetrieval={3}, MintTokenCreation={4}, POST={5})", httpStatusCode, (now5 - now).TotalMilliseconds, (now2 - now).TotalMilliseconds, (now3 - now2).TotalMilliseconds, (now4 - now3).TotalMilliseconds, (now5 - now4).TotalMilliseconds);
				}
				else
				{
					ULS.SendTraceTag(8938645u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] Claim is not encoded.");
				}
			}
			else
			{
				ULS.SendTraceTag(8938646u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] ClaimProviderManager is null.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8938650u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "[S2O] Echoing of signal to OLS Office Graph threw exception: Message={0} StackTrace={1}", ex.Message, ex.StackTrace);
		}
	}

	private void ValidateSignal(AnalyticsSignal signal)
	{
		if (string.IsNullOrWhiteSpace(signal.Actor.Id))
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { "signal.Actor.Id" }));
		}
		if (signal.Action == null)
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { "signal.Action" }));
		}
		if (string.IsNullOrWhiteSpace(signal.Action.ActionType))
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { "signal.Action.ActionType" }));
		}
		if (signal.Action.ActionType.Length > 64)
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMaximumLength), new object[2] { "signal.Action.ActionType", 64 }));
		}
		if (signal.Item == null)
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { "signal.Item" }));
		}
		if (string.IsNullOrWhiteSpace(signal.Item.Id))
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { "signal.Item.Id" }));
		}
		if (string.IsNullOrWhiteSpace(signal.Source))
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { "signal.Source" }));
		}
		if (signal.Source.Length > 64)
		{
			throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMaximumLength), new object[2] { "signal.Source", 64 }));
		}
		if (VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.ValidateSignals) && SignalValidators.TryGetValue(signal.Action.ActionType, out var value))
		{
			value.ValidateSignal(signal);
		}
	}

	private bool SignalExpired(AnalyticsSignal signal)
	{
		if (signal.Action.ExpireTime < DateTime.UtcNow)
		{
			return true;
		}
		return false;
	}

	public void SendAnalyticsSignals(IList<AnalyticsSignal> signals)
	{
		SendAnalyticsSignals(signals, new SignalStoreArguments());
	}

	public SignalStoreResult SendAnalyticsSignals(IList<AnalyticsSignal> signals, SignalStoreArguments arguments)
	{
		if (!SearchAdminUtils.IsSpo())
		{
			ULS.SendTraceTag(8205252u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Monitorable, "OnPrem deployment. Restrict access to SignalStore.");
			throw new NotImplementedException();
		}
		SignalStoreResult result = new SignalStoreResult();
		if (signals == null)
		{
			ULS.SendTraceTag(3675162u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Verbose, "No signals specified");
			return result;
		}
		ULS.SendTraceTag(3675163u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "Adding signals to database");
		Stopwatch stopwatch = null;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx))
		{
			stopwatch = Stopwatch.StartNew();
		}
		int num = 0;
		SearchAnalyticsApi searchAnalyticsApi;
		try
		{
			searchAnalyticsApi = new SearchAnalyticsApi(app);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3675164u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Monitorable, "Failed to create SearchAnalyticsApi: {0}", ex);
			throw;
		}
		bool flag = false;
		foreach (AnalyticsSignal signal in signals)
		{
			try
			{
				ValidateSignal(signal);
				EnforceSignalValues(signal);
				if (SignalExpired(signal))
				{
					signal.Source = null;
					flag = true;
					ULS.SendTraceTag(3760777u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "Ignoring already expired signal (expire time:{0})", signal.Action.ExpireTime);
				}
				else
				{
					num++;
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(3675165u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "Signal <name>{0}</name> failed validation: {1}", signal, ex2.Message);
				ULS.SendTraceTag(3675166u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "Signal failed validation: {0}", ex2);
				throw;
			}
		}
		if (flag)
		{
			signals = signals.Where((AnalyticsSignal signal) => signal.Source != null).ToList();
		}
		try
		{
			result = searchAnalyticsApi.SignalStore.BatchAppendSignals(signals);
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(3675167u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Monitorable, "Failed to store signals in the database: {0}", ex3);
			throw;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx) && stopwatch != null)
		{
			ULS.SendTraceTag(3675168u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "Added {0} signals to database in {1} ms", num, stopwatch.ElapsedMilliseconds);
		}
		AnalyticsSignal analyticsSignal = signals.FirstOrDefault();
		if (analyticsSignal != null && analyticsSignal.Actor != null && VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.EchoSignalsToOls, analyticsSignal.Actor.TenantId.ToString()))
		{
			ULS.SendTraceTag(8938651u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "[S2O] EchoSignalsToOls feature is enabled for tenant {0}", analyticsSignal.Actor.TenantId);
			EchoSignalToOls(analyticsSignal);
		}
		SignalUserEngagement.LogSignalsUserEngagement(signals);
		if (VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.ConversationalLatency) && app.IsPaused() == 0)
		{
			try
			{
				IList<AnalyticsSignal> list = signals.Where((AnalyticsSignal signal) => (signal.Action.ActionType == "Tag" || (signal.Action.ActionType == "Follow" && VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.ConversationalLatencyFollow))) && (signal.Action.Properties == null || !signal.Action.Properties.ContainsKey("BypassConversationalLatency"))).ToList();
				if (list.Count > 0)
				{
					ConversationalLatencyManager.GetInstance().WriteConversationalLatencySignals(app, list);
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(5825039u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "ConversationalLatencyManager: Unexpected failure - {0}", ex4.ToString());
			}
		}
		return result;
	}

	public AnalyticsItemData GetAnalyticsItemData(int eventType, Guid tenantId, Guid siteId, string itemId)
	{
		return reportingApi.GetAnalyticsItemData(eventType, tenantId, siteId, itemId);
	}

	public IList<AnalyticsItemData> GetAnalyticsItemsData(int eventType, Guid tenantId, Guid siteId, IList<string> itemIds)
	{
		return reportingApi.GetAnalyticsItemsData(eventType, tenantId, siteId, itemIds);
	}

	public AnalyticsItemDataBatch GetGlobalAnalyticsItemDataBatch(int eventType, DateTime since, int batchSize, ContinuationTokenItemData token)
	{
		return reportingApi.GetGlobalAnalyticsItemDataBatch(eventType, since, batchSize, token);
	}

	public AnalyticsItemData GetRollupAnalyticsItemData(int eventType, Guid tenantId, Guid siteId, Guid scopeId)
	{
		return GetAnalyticsItemData(eventType, tenantId, siteId, ((scopeId == Guid.Empty) ? siteId : scopeId).ToString("D"));
	}

	public AnalyticsItemData GetTenantAnalyticsItemData(int eventType, Guid tenantId)
	{
		return GetRollupAnalyticsItemData(eventType, tenantId, tenantId, tenantId);
	}

	public IList<QueryReportData> GetSearchReport(int reportType, Guid tenantId, Guid siteId, DateTime reportDate, bool bDaily, uint maxRows)
	{
		return reportingApi.GetSearchReport(reportType, tenantId, siteId, reportDate, bDaily, maxRows);
	}

	public AnalyticsTenantSettingsData GetRawAnayticsTenantSettings(Guid tenantId)
	{
		return reportingApi.GetTenantSettings(tenantId);
	}

	public void UpsertRawAnalyticsTenantSettings(AnalyticsTenantSettingsData ts)
	{
		if (ts == null)
		{
			throw new ArgumentNullException("ts");
		}
		if (ts.Version != 0)
		{
			reportingApi.UpdateTenantSettings(ts.TenantId, ts);
		}
		else
		{
			reportingApi.InsertTenantSettings(ts.TenantId, ts);
		}
	}

	public void DeleteAnalyticsTenantSettings(Guid tenantId)
	{
		reportingApi.DeleteTenantSettings(tenantId);
	}

	public AnalyticsTenantSettingsDataBatch GetRawAnalyticsTenantSettingsBatch(int batchSize, Guid lastTenantId)
	{
		return reportingApi.GetTenantSettingsBatch(batchSize, lastTenantId);
	}

	private AnalyticsTenantConfig GetTenantConfig(Guid tenantId, bool throwOnMissing)
	{
		AnalyticsTenantSettingsData rawAnayticsTenantSettings = GetRawAnayticsTenantSettings(tenantId);
		AnalyticsTenantConfig analyticsTenantConfig = null;
		if (rawAnayticsTenantSettings != null)
		{
			return new AnalyticsTenantConfig(rawAnayticsTenantSettings);
		}
		if (throwOnMissing)
		{
			ULS.SendTraceTag(843924u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsTenantConfig for tenant {0} is null", tenantId.ToString());
			throw new InvalidOperationException();
		}
		return new AnalyticsTenantConfig(tenantId);
	}

	public AnalyticsTenantConfig GetAnalyticsTenantConfiguration(Guid tenantId)
	{
		return GetTenantConfig(tenantId, throwOnMissing: false);
	}

	private AnalyticsEventTypeDefinitionCollection GetTenantEventTypeDefinitions(Guid tenantId, bool throwOnMissing)
	{
		AnalyticsTenantConfig tenantConfig = GetTenantConfig(tenantId, throwOnMissing);
		if (tenantConfig == null || tenantConfig.EventTypeDefinitions == null || tenantConfig.EventTypeDefinitions.Count == 0)
		{
			if (throwOnMissing)
			{
				ULS.SendTraceTag(843925u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AppEventTypeDefinitionCollection for tenant {0} is null", tenantId.ToString());
				throw new InvalidOperationException();
			}
			return null;
		}
		return tenantConfig.EventTypeDefinitions;
	}

	public AnalyticsEventTypeDefinition GetRegisteredAnalyticsEventTypeDefinition(Guid tenantId, Guid appEventTypeId)
	{
		return GetTenantEventTypeDefinitions(tenantId, throwOnMissing: false)?[appEventTypeId];
	}

	public AnalyticsEventTypeDefinition GetAnalyticsEventTypeDefinition(Guid tenantId, int eventType)
	{
		AnalyticsEventTypeDefinitionCollection analyticsEventTypeDefinitionCollection = null;
		return ((!AnalyticsEventTypeDefinition.IsCustomEventTypeId(eventType)) ? GetTenantEventTypeDefinitions(Guid.Empty, throwOnMissing: true) : GetTenantEventTypeDefinitions(tenantId, throwOnMissing: false))?[eventType];
	}

	public IList<AnalyticsEventTypeDefinition> GetAnalyticsEventTypeDefinitions(Guid tenantId, AnalyticsEventTypes filter)
	{
		List<AnalyticsEventTypeDefinition> list = new List<AnalyticsEventTypeDefinition>();
		AnalyticsEventTypeDefinitionCollection analyticsEventTypeDefinitionCollection = null;
		if ((filter & AnalyticsEventTypes.Custom) != AnalyticsEventTypes.None)
		{
			analyticsEventTypeDefinitionCollection = GetTenantEventTypeDefinitions(tenantId, throwOnMissing: false);
			if (analyticsEventTypeDefinitionCollection != null)
			{
				foreach (AnalyticsEventTypeDefinition item in analyticsEventTypeDefinitionCollection)
				{
					if (AnalyticsEventTypeDefinition.IsCustomEventTypeId(item.EventTypeId))
					{
						list.Add(item);
					}
				}
			}
		}
		bool flag = (filter & AnalyticsEventTypes.Standard) != 0;
		bool flag2 = (filter & AnalyticsEventTypes.Internal) != 0;
		if (flag || flag2)
		{
			AnalyticsEventTypeDefinitionCollection analyticsEventTypeDefinitionCollection2 = ((tenantId == Guid.Empty && analyticsEventTypeDefinitionCollection != null) ? analyticsEventTypeDefinitionCollection : GetTenantEventTypeDefinitions(Guid.Empty, throwOnMissing: true));
			foreach (AnalyticsEventTypeDefinition item2 in analyticsEventTypeDefinitionCollection2)
			{
				if (flag && AnalyticsEventTypeDefinition.IsStandardEventTypeId(item2.EventTypeId))
				{
					list.Add(item2);
				}
				if (flag2 && AnalyticsEventTypeDefinition.IsInternalEventTypeId(item2.EventTypeId))
				{
					list.Add(item2);
				}
			}
		}
		return list;
	}

	public void DeleteAllUsageDataForTenant(Guid tenantId)
	{
		reportingApi.SetPendingDelete(tenantId, Guid.Empty, AnalyticsDeleteScopes.DeleteScope_Tenant, 0);
	}

	public void DeleteRecommendationsDataForTenant(Guid tenantId)
	{
		reportingApi.SetPendingDelete(tenantId, Guid.Empty, AnalyticsDeleteScopes.DeleteScope_TenantRecs, 0);
	}

	public void DeleteStandardEventUsageDataForTenant(Guid tenantId, int eventType)
	{
		reportingApi.SetPendingDelete(tenantId, Guid.Empty, AnalyticsDeleteScopes.DeleteScope_Tenant, eventType);
	}

	public void DeleteCustomEventUsageDataForTenant(Guid tenantId, Guid appEventTypeId)
	{
		AnalyticsEventTypeDefinition registeredAnalyticsEventTypeDefinition = GetRegisteredAnalyticsEventTypeDefinition(tenantId, appEventTypeId);
		if (registeredAnalyticsEventTypeDefinition != null)
		{
			reportingApi.SetPendingDelete(tenantId, Guid.Empty, AnalyticsDeleteScopes.DeleteScope_Tenant, registeredAnalyticsEventTypeDefinition.EventTypeId);
			return;
		}
		throw new ArgumentOutOfRangeException("appEventTypeId");
	}

	public void DeleteStandardEventUsageDataForSite(Guid tenantId, Guid siteId, int eventType)
	{
		reportingApi.SetPendingDelete(tenantId, siteId, AnalyticsDeleteScopes.DeleteScope_Site, eventType);
	}

	public void DeleteCustomEventUsageDataForSite(Guid tenantId, Guid siteId, Guid appEventTypeId)
	{
		AnalyticsEventTypeDefinition registeredAnalyticsEventTypeDefinition = GetRegisteredAnalyticsEventTypeDefinition(tenantId, appEventTypeId);
		if (registeredAnalyticsEventTypeDefinition != null)
		{
			reportingApi.SetPendingDelete(tenantId, siteId, AnalyticsDeleteScopes.DeleteScope_Site, registeredAnalyticsEventTypeDefinition.EventTypeId);
			return;
		}
		throw new ArgumentOutOfRangeException("appEventTypeId");
	}
}
