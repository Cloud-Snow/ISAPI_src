using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Management;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.Threading;
using System.Xml;
using System.Xml.Xsl;
using BihConsumerInterop;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.Common.Utils.Collections;
using Microsoft.Ceres.Common.WcfUtils;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Clustering;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.CoreServices.Tools.Management.SystemController;
using Microsoft.Ceres.CoreServices.Utils.Async;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Model;
using Microsoft.Ceres.SearchCore.Services.Indexes.GraphServerIndex;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.ContentProcessing;
using Microsoft.Office.Server.Search.Administration.ContentPush;
using Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;
using Microsoft.Office.Server.Search.Administration.DataConsistency;
using Microsoft.Office.Server.Search.Administration.EmailDigest;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.Office.Server.Search.Administration.TopologyExport;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.Office.Server.Search.ContentProcessing.Util;
using Microsoft.Office.Server.Search.ContentPush;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Search.DocumentPreview;
using Microsoft.Office.Server.Search.Monitoring;
using Microsoft.Office.Server.Search.Portability;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Diagnostics;
using Microsoft.Office.Server.Search.Query.Gateway;
using Microsoft.Office.Server.Search.Query.Ims.LoadBalancer;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Search.Query.Throttling;
using Microsoft.Office.Server.Search.RankerTuning;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Search.Utilities;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.DocumentPreview;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("1DD1DB1D-8A07-4E27-9249-B7D328818FA2")]
[Microsoft.Office.Server.Search.Administration.SearchServiceApplicationBackupBehavior]
[ServiceBehavior(IncludeExceptionDetailInFaults = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[Upgradable]
public sealed class SearchServiceApplication : SPScaleOutDatabaseServiceApplicationBase, IInternalSearchServiceApplication, ISearchServiceApplication, ISearchQueryServiceApplication, ISearchSiteAdministrationServiceApplication, IQuerypipelineManager, IDiscoveryServiceApplication, IAnalyticsServiceApplication, IQueryRuleOperations, ISearchHealthMonitoringServiceApplication, IRankingTunerServiceApplication, ISchemaOperations, ISearchAdminServiceApplication, ISearchQueryConfigurationPortabilityHandler, IQueryClientTypeOperations, IBackupRestore, ISearchSettingsProvider, Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication
{
	internal delegate void SearchServiceApplicationUpdateDelegate();

	private enum BackupRestoreProperties
	{
		AlertsEnabled,
		AlertNotificationQuota,
		AlertNotificationFormat,
		AlertNotificationFormatVersion,
		AutomaticallyCreatedStartAddresses,
		DiacriticSensitive,
		DefaultSearchProvider,
		EnableHitHighlighting,
		FarmIdsForAlerts,
		Indexer,
		IndexLocation,
		MinutesBeforeAbandoningQueryComponent,
		MinimumReadyQueryComponentsPerPartition,
		NextDatabaseCleanup,
		PluggableSecurityTrimmerIds,
		PluggableSecurityTrimmerTypeNames,
		PluggableSecurityTrimmerProperties,
		PluggableSecurityTrimmerPrePhase,
		QueryAccessList,
		QuerySuggestionsEnabled,
		TripleDESKey,
		VerboseQueryMonitoring,
		VerboseSubFlowTiming,
		NameNormalizationEnabled,
		NameNormalizationPreferredNamePID,
		PersonalQuerySuggestionsEnabled,
		HeadQueryFrequencyThreshold,
		LatencyBasedQueryThrottling,
		CpuBasedQueryThrottling,
		LoadBasedQueryThrottling,
		LatencyBasedQueryThrottlingGoal,
		LatencyBasedQueryThrottlingMultipliers,
		CpuBasedQueryThrottlingThreshold,
		LoadBasedQueryThrottlingThreshold,
		UseSimpleSchemaUI,
		QscProperties,
		LingComponentsStatusProperties,
		ContentProcessingEnrichmentServiceEndpoint,
		ContentProcessingEnrichmentServiceInputFields,
		ContentProcessingEnrichmentServiceOutputFields,
		ContentProcessingEnrichmentServiceHiddenFields,
		ContentProcessingEnrichmentServiceReadOnlyFields,
		ContentProcessingEnrichmentServiceTimeout,
		ContentProcessingEnrichmentServiceMaxFieldSize,
		ContentProcessingEnrichmentServiceMaxRecordSize,
		ContentProcessingEnrichmentServiceTrigger,
		ContentProcessingEnrichmentServiceFailureMode,
		ContentProcessingEnrichmentServiceDebugMode,
		ContentProcessingEnrichmentServiceSendRawData,
		ContentProcessingEnrichmentServiceMaxRawDataSize,
		SearchCenterUrl,
		SharedSearchBoxSettings,
		DefaultQueryTimeout,
		MaxQueryTimeout,
		MinimumPartialQueryTimeout,
		MaxKeywordQueryTextLength,
		DiscoveryMaxKeywordQueryTextLength,
		MaxRankingModels,
		RecommendationsProperties,
		AesEncryptionKey,
		DiscoveryMaxRowLimit,
		MaxRowLimit,
		AllowPartialResults,
		AllowQueryDebugMode,
		DisablePreviewMetadataSubmission,
		SearchContentServiceEndpoint,
		CloudIndex,
		SharedServiceMonitoringEnabled,
		SharedServiceMonitoringInterval,
		SharedServiceMonitoringTenant,
		UseSearchSettingDbForLanguageResources
	}

	private enum BackupRestoreStatus
	{
		None,
		BackupStart,
		BackupFirstPhase,
		BackupSecondPhase,
		BackupEnd,
		BackupNotRunningCleanup,
		RestoreStart,
		RestoreDataRestore,
		RestoreFixingTopology,
		RestoreUpgrading,
		RestorePostUpgrade,
		RestoreEnd
	}

	private enum BackupCleanupStatus
	{
		None,
		IndexControllerCrawlsResumeRequested,
		IndexControllerCrawlsResumed,
		IndexControllerMasterMergeResumeRequested,
		IndexControllerMasterMergeResumed,
		ManagementAgentsResumed,
		CrawlsAndFeedingResumeRequested,
		CrawlsAndFeedingResumed
	}

	internal class _ImsQueryInternalType : AbstractDisposePattern, Microsoft.Office.Server.Search.Query.IImsService
	{
		private delegate T ImsBackedOperation<out T>(Microsoft.Office.Server.Search.Query.IImsService channel);

		private const int ChannelFactoryRetriesBeforeLogging = 10;

		private const string ImsEndpointConfigurationName = "ImsClientConfig";

		private ISearchQueryServiceApplication searchApp;

		private ChannelFactory<Microsoft.Office.Server.Search.Query.IImsService> channelFactory;

		private readonly object channelFactoryLock = new object();

		private int channelFactoryRetries;

		private bool shuttingDown;

		private int _LoadBalancerRetries = -1;

		private int _Timeouts;

		private Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsClientSettings clientSettings;

		private Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsLoadBalancer imsLoadBalancerPre;

		internal ChannelFactory<Microsoft.Office.Server.Search.Query.IImsService> ChannelFactory
		{
			get
			{
				if (channelFactory != null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204062u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "SearchServiceApplication : Channelfactory state = {0}", channelFactory.State);
				}
				if ((channelFactory == null || channelFactory.State != CommunicationState.Opened) && !shuttingDown)
				{
					lock (channelFactoryLock)
					{
						channelFactoryRetries++;
						if (channelFactoryRetries > 10)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204063u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplicationP::GetChannel-- {0} consecutive unsuccessful attempts to (re)create channel factory", channelFactoryRetries);
							channelFactoryRetries = 0;
						}
						if ((channelFactory == null || channelFactory.State != CommunicationState.Opened) && !shuttingDown)
						{
							if (clientSettings.CreateChannelFactory != null)
							{
								channelFactory = clientSettings.CreateChannelFactory("ImsClientConfig");
							}
							else
							{
								channelFactory = new ChannelFactory<Microsoft.Office.Server.Search.Query.IImsService>("ImsClientConfig");
								channelFactory.ConfigureCredentials(SPServiceAuthenticationMode.Claims);
							}
							CorrelationEndPointBehavior.Attach(channelFactory);
						}
					}
				}
				return channelFactory;
			}
		}

		public _ImsQueryInternalType(ISearchQueryServiceApplication searchApp, Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsClientSettings clientSettings)
		{
			if (searchApp == null)
			{
				throw new ArgumentNullException("searchApp");
			}
			this.searchApp = searchApp;
			this.clientSettings = clientSettings;
			if (!clientSettings.UseStaticLoadBalancer)
			{
				imsLoadBalancerPre = Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsLoadBalancer.StartNew(searchApp, DoImsQueryExecute, clientSettings);
			}
		}

		internal void ImsCheckProperties(QueryProperties properties)
		{
			if (!(properties is KeywordQueryProperties))
			{
				throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.NotSupported, ""));
			}
			properties[QueryProperties.SearchApplicationIdKey] = clientSettings.Id;
			properties.ResultsProvider = Microsoft.Office.Server.Search.Query.SearchProvider.SharepointSearch;
			if (Microsoft.Office.Server.Search.Utilities.SPSearchUtility.IsVersionO14(properties.ContractVersion))
			{
				int timeout = properties.Timeout;
				properties.Timeout = timeout;
			}
		}

		public string GetSearchTerms(KeywordQueryProperties properties)
		{
			ImsCheckProperties(properties);
			return DoSpLoadBalancedImsOp((Microsoft.Office.Server.Search.Query.IImsService serviceApplication) => serviceApplication.GetSearchTerms(properties), properties, "GetSearchTerms");
		}

		public ResultTableCollection Execute(QueryProperties properties, Guid ssaId)
		{
			ImsCheckProperties(properties);
			Stopwatch stopwatch = new Stopwatch();
			stopwatch.Start();
			ResultTableCollection resultTableCollection = null;
			bool querySuccess = false;
			try
			{
				resultTableCollection = DoSpImsOp((Microsoft.Office.Server.Search.Query.IImsService serviceApplication) => serviceApplication.Execute(properties, clientSettings.Id), properties, "Execute", properties.DirectImsEndpointUri);
				querySuccess = true;
			}
			finally
			{
				stopwatch.Stop();
				if (resultTableCollection != null)
				{
					resultTableCollection.IMSProxyTime = (int)stopwatch.ElapsedMilliseconds;
				}
				if (clientSettings.QueryPerformanceCounterManager != null)
				{
					clientSettings.QueryPerformanceCounterManager.QueryDone(querySuccess, _LoadBalancerRetries, _Timeouts);
				}
			}
			return resultTableCollection;
		}

		public QuerySuggestionResults GetQuerySuggestionsWithResults(QueryProperties properties, int iNumberOfQuerySuggestions, int iNumberOfResultSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters, bool fPrefixMatchAllTerms)
		{
			if (properties == null)
			{
				return null;
			}
			ImsCheckProperties(properties);
			return DoSpLoadBalancedImsOp((Microsoft.Office.Server.Search.Query.IImsService serviceApplication) => serviceApplication.GetQuerySuggestionsWithResults(properties, iNumberOfQuerySuggestions, iNumberOfResultSuggestions, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms), properties, "GetQuerySuggestionsWithResults");
		}

		public IDictionary<string, string> GetServiceProperties()
		{
			return DoSpLoadBalancedImsOp((Microsoft.Office.Server.Search.Query.IImsService serviceApplication) => serviceApplication.GetServiceProperties(), null, "GetServiceProperties");
		}

		public QueryAutoCompletionResults GetQueryCompletions(QueryProperties properties, int numberOfCompletions, string sources, int cursorPosition)
		{
			if (properties == null)
			{
				return null;
			}
			ImsCheckProperties(properties);
			return DoSpLoadBalancedImsOp((Microsoft.Office.Server.Search.Query.IImsService serviceApplication) => serviceApplication.GetQueryCompletions(properties, numberOfCompletions, sources, cursorPosition), properties, "GetQueryCompletions");
		}

		private T DoImsOp<T>(ImsBackedOperation<T> imsCall, string endpointName, Microsoft.Office.Server.Search.Query.IImsService serviceApplication, string operationName)
		{
			DateTime now = DateTime.Now;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(643594u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::EndPoint: {0}", endpointName);
			IChannel channel = (IChannel)serviceApplication;
			try
			{
				T result;
				using (new SPMonitoredScope(operationName))
				{
					result = imsCall(serviceApplication);
				}
				double totalMilliseconds = DateTime.Now.Subtract(now).TotalMilliseconds;
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(643595u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Id:{1} Elapsed Time: {2} App Name/ID: {3}, EndPoint: {4}", operationName, string.Empty, totalMilliseconds.ToString(CultureInfo.InvariantCulture), clientSettings.ApplicationName, endpointName);
				channel.Close();
				return result;
			}
			catch (FaultException<SearchServiceApplicationFault>)
			{
				channel.Close();
				throw;
			}
			catch (FaultException<Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault>)
			{
				channel.Close();
				throw;
			}
			finally
			{
				if (channel.State != CommunicationState.Closed)
				{
					channel.Abort();
				}
			}
		}

		private void DoImsQueryExecute(QueryProperties queryProperties, LoadBalancedUriEndpoint endPoint)
		{
			try
			{
				Uri address = endPoint.Address;
				string text = ((address == null) ? string.Empty : address.ToString());
				Microsoft.Office.Server.Search.Query.IImsService channel = GetChannel(address, queryProperties);
				if (channel == null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4321379u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Ims::Execute alive-query -- Client was shut down while probing endpoint {0}", endPoint.Address);
					return;
				}
				IContextChannel contextChannel = (IContextChannel)channel;
				int num = queryProperties.Timeout;
				if (num == 0)
				{
					num = clientSettings.DefaultQueryTimeout;
				}
				if (queryProperties.WcfTimeout > 0 && num > queryProperties.WcfTimeout)
				{
					num = queryProperties.Timeout;
				}
				contextChannel.OperationTimeout = TimeSpan.FromMilliseconds(num);
				DoImsOp((Microsoft.Office.Server.Search.Query.IImsService serviceApplication) => serviceApplication.Execute(queryProperties, clientSettings.Id), text, channel, "Execute");
				endPoint.Update(LoadBalancerStatus.Succeeded, LoadBalancedUriEndpoint.QueryProgress.Reset);
				ImsEvents.SendQueryProcessingComponentAvailableEvent(text);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(643597u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::Execute alive-query --Succeeded and the endpoint {0} will be reactivated.", text);
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1668237u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::Execute alive-query --Error occured and the endpoint {0} will not be reactivated: {1}", endPoint.Address, ex.ToString());
			}
		}

		private void TimedOut(string caller, string operationName, int timeout)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3483015u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}::{1}--timed out after {2} ms", caller, operationName, timeout);
			throw new TimeoutException();
		}

		private void ThrowGenericQueryException(string operationName, string message)
		{
			if (!string.Equals(operationName, "Execute"))
			{
				return;
			}
			throw new InternalQueryErrorException(message);
		}

		private T DoSpImsOp<T>(ImsBackedOperation<T> imsCall, QueryProperties properties, string operationName, Uri directImsUri = null)
		{
			return (directImsUri != null) ? DoSpDirectImsOp(imsCall, properties, operationName, directImsUri) : DoSpLoadBalancedImsOp(imsCall, properties, operationName);
		}

		private T DoSpDirectImsOp<T>(ImsBackedOperation<T> imsCall, QueryProperties properties, string operationName, Uri imsEndpoint)
		{
			int num = clientSettings.DefaultQueryTimeout;
			int num2 = 120000;
			if (properties != null)
			{
				num = properties.Timeout;
				num2 = properties.WcfTimeout;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204065u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication::{0}--timeouts={1},{2} Direct call against IMS EndPoint:{3} ", operationName, num, num2, imsEndpoint.ToString());
			Stopwatch stopwatch = new Stopwatch();
			stopwatch.Start();
			if (num == 0)
			{
				num = clientSettings.DefaultQueryTimeout;
			}
			if (num < num2)
			{
				num = num2;
			}
			if (num2 == 0)
			{
				num2 = int.MaxValue;
			}
			try
			{
				Microsoft.Office.Server.Search.Query.IImsService channel = GetChannel(imsEndpoint, properties);
				if (channel == null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4321408u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Ims::{0} -- Operation was aborted because client is shutting down", operationName);
					throw new CommunicationObjectAbortedException("Operation was aborted because client is shutting down");
				}
				IContextChannel contextChannel = (IContextChannel)channel;
				IChannel channel2 = (IChannel)channel;
				long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
				long num3 = num - elapsedMilliseconds;
				if (num3 < 0)
				{
					TimedOut("SearchServiceAplication", "DoSPDirectImsOp - GetChannel", num);
				}
				else if (num3 > num2)
				{
					num3 = num2;
				}
				contextChannel.OperationTimeout = TimeSpan.FromMilliseconds(num3);
				try
				{
					channel2 = null;
					return DoImsOp(imsCall, imsEndpoint.ToString(), channel, operationName);
				}
				catch (TimeoutException ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(643596u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex.ToString());
					_Timeouts++;
					ThrowGenericQueryException(operationName, "Operation sent to IMS endpoint timed out");
					throw;
				}
				catch (FaultException<SearchServiceApplicationFault> ex2)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(643598u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex2.ToString());
					if (ex2.Detail.FaultType == SearchServiceApplicationFaultType.Timeout)
					{
						_Timeouts++;
					}
					Microsoft.Office.Server.Search.Query.ExceptionUtilities.ThrowImsServiceBackwardCompatibleException(ex2);
					throw;
				}
				catch (FaultException<Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault> ex3)
				{
					Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleQueryPipelineFaultInSsaProxy(ex3, operationName);
					throw;
				}
				catch (FaultException<ExceptionDetail> ex4)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204066u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex4.ToString());
					throw;
				}
				catch (CommunicationException ex5)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204067u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex5.ToString());
					ThrowGenericQueryException(operationName, "Operation sent to IMS endpoint failed: Resource saturation, try again later.");
					throw;
				}
				catch (Exception ex6)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204096u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex6.ToString());
					ThrowGenericQueryException(operationName, ex6.Message);
					throw;
				}
				finally
				{
					if (channel2 != null && channel2.State != CommunicationState.Closed)
					{
						channel2.Abort();
					}
				}
			}
			catch (Exception ex7)
			{
				Guid guid = Microsoft.Office.Server.Diagnostics.ULS.CorrelationGet();
				string text = ex7.ToString();
				if (text.Length > 1536)
				{
					text = text.Substring(0, 1536);
				}
				Microsoft.Office.Server.Diagnostics.ULSEvent.eventQueryError.Send(clientSettings.Id.ToString(), guid.ToString(), operationName, text);
				throw;
			}
		}

		private T DoSpLoadBalancedImsOp<T>(ImsBackedOperation<T> imsCall, QueryProperties properties, string operationName)
		{
			Stopwatch stopwatch = new Stopwatch();
			stopwatch.Start();
			Stopwatch stopwatch2 = new Stopwatch();
			Microsoft.Office.Server.Search.Query.CallAndProbeState callAndProbeState = Microsoft.Office.Server.Search.Query.CallAndProbeState.NotYetRun;
			Microsoft.Office.Server.Search.Query.CallAndProbeState callAndProbeState2 = Microsoft.Office.Server.Search.Query.CallAndProbeState.NotYetRun;
			int num = clientSettings.DefaultQueryTimeout;
			int num2 = 120000;
			if (properties != null)
			{
				num = properties.Timeout;
				num2 = properties.WcfTimeout;
			}
			if (Microsoft.Office.Server.Diagnostics.ULS.ShouldTrace(Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3483016u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "ImsLoadBalancer::{0}--timeouts={1},{2}", operationName, num, num2);
			}
			if (num == 0)
			{
				num = clientSettings.DefaultQueryTimeout;
			}
			if (num < num2)
			{
				num = num2;
			}
			if (num2 == 0)
			{
				num2 = int.MaxValue;
			}
			Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsLoadBalancer imsLoadBalancer = imsLoadBalancerPre;
			if (imsLoadBalancer == null)
			{
				imsLoadBalancer = Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsLoadBalancer.Instance(searchApp, DoImsQueryExecute, clientSettings);
			}
			RoundRobinLoadBalancerContext roundRobinLoadBalancerContext = imsLoadBalancer.BeginOperation(clientSettings.QueryPerformanceCounterManager);
			try
			{
				while (true)
				{
					string empty = string.Empty;
					IChannel channel = null;
					_LoadBalancerRetries++;
					try
					{
						Uri endpointAddress = roundRobinLoadBalancerContext.EndpointAddress;
						empty = ((endpointAddress == null) ? string.Empty : endpointAddress.ToString());
						Microsoft.Office.Server.Search.Query.IImsService channel2 = GetChannel(endpointAddress, properties);
						if (channel2 == null)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4321409u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Ims::{0} -- Operation was aborted because client is shutting down", operationName);
							break;
						}
						channel = (IChannel)channel2;
						IContextChannel contextChannel = (IContextChannel)channel2;
						long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
						long num3 = num - elapsedMilliseconds;
						if (num3 < 0)
						{
							TimedOut("ImsLoadBalancer", operationName, num);
						}
						else if (num3 > num2)
						{
							num3 = num2;
						}
						if (callAndProbeState2 == Microsoft.Office.Server.Search.Query.CallAndProbeState.NotYetRun && imsLoadBalancer.HasMultipleEndpoints && clientSettings.ProbeTimeout < (double)num3 && roundRobinLoadBalancerContext.IsProbeExpired())
						{
							callAndProbeState2 = Microsoft.Office.Server.Search.Query.CallAndProbeState.Running;
							if (Microsoft.Office.Server.Diagnostics.ULS.ShouldTrace(Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium))
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3483017u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "ImsLoadBalancer::{0}--Probing endpoint: More than {1} ms since last invocation of endpoint {2}", operationName, clientSettings.ProbeInterval.ToString(CultureInfo.InvariantCulture), empty);
							}
							string value = "<probing not complete>";
							using (new SPMonitoredScope("imsProbe"))
							{
								contextChannel.OperationTimeout = TimeSpan.FromMilliseconds(clientSettings.ProbeTimeout);
								try
								{
									stopwatch2.Start();
									IDictionary<string, string> serviceProperties = channel2.GetServiceProperties();
									if (!serviceProperties.TryGetValue("ServiceName", out value))
									{
										value = "<property undefined>";
									}
									roundRobinLoadBalancerContext.RecordServiceProperties(serviceProperties);
									stopwatch2.Stop();
								}
								catch (ActionNotSupportedException)
								{
									roundRobinLoadBalancerContext.RecordServiceProperties(null);
									value = "<old service does not support service properties>";
								}
								finally
								{
									callAndProbeState2 = Microsoft.Office.Server.Search.Query.CallAndProbeState.Failed;
								}
							}
							if (Microsoft.Office.Server.Diagnostics.ULS.ShouldTrace(Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium))
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3483018u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "ImsLoadBalancer::{0}--Successful endpoint probe of {1} ({2} ms), service name= {3}", operationName, empty, stopwatch.ElapsedMilliseconds - elapsedMilliseconds, value);
							}
							callAndProbeState2 = Microsoft.Office.Server.Search.Query.CallAndProbeState.Suceeded;
							roundRobinLoadBalancerContext.RecordSuccessfulInvocation();
						}
						callAndProbeState = Microsoft.Office.Server.Search.Query.CallAndProbeState.Running;
						contextChannel.OperationTimeout = TimeSpan.FromMilliseconds(num3);
						channel = null;
						T result;
						try
						{
							result = DoImsOp(imsCall, empty, channel2, operationName);
						}
						finally
						{
							callAndProbeState = Microsoft.Office.Server.Search.Query.CallAndProbeState.Failed;
						}
						callAndProbeState = Microsoft.Office.Server.Search.Query.CallAndProbeState.Suceeded;
						return result;
					}
					catch (TimeoutException ex2)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204097u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex2.ToString());
						_Timeouts++;
						Microsoft.Office.Server.Search.Query.FailureCategory failureCategory = Microsoft.Office.Server.Search.Query.FailureCategory.ServerFailure;
						if (callAndProbeState == Microsoft.Office.Server.Search.Query.CallAndProbeState.NotYetRun)
						{
							if ((double)stopwatch2.ElapsedMilliseconds > 4.0 * clientSettings.ProbeTimeout)
							{
								callAndProbeState2 = Microsoft.Office.Server.Search.Query.CallAndProbeState.LongTimeout;
								failureCategory = Microsoft.Office.Server.Search.Query.FailureCategory.ClientFailure;
							}
							else
							{
								callAndProbeState2 = Microsoft.Office.Server.Search.Query.CallAndProbeState.Timeout;
							}
						}
						else
						{
							callAndProbeState = Microsoft.Office.Server.Search.Query.CallAndProbeState.Timeout;
						}
						FailEndpoint(roundRobinLoadBalancerContext, failureCategory, operationName, "Operation sent to IMS timed out");
						continue;
					}
					catch (FaultException<SearchServiceApplicationFault> ex3)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204098u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex3.ToString());
						if (ex3.Detail.FaultType == SearchServiceApplicationFaultType.Timeout)
						{
							_Timeouts++;
						}
						roundRobinLoadBalancerContext.ProbeBeforeNextInvocation();
						if (Microsoft.Office.Server.Search.Query.ExceptionUtilities.IsExceptionTriggerImsEndpointFailure(ex3))
						{
							FailEndpoint(roundRobinLoadBalancerContext, Microsoft.Office.Server.Search.Query.FailureCategory.ServerFailure, operationName, ex3.Detail.Message);
						}
						Microsoft.Office.Server.Search.Query.ExceptionUtilities.ThrowImsServiceBackwardCompatibleException(ex3);
						throw;
					}
					catch (FaultException<Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault> ex4)
					{
						roundRobinLoadBalancerContext.ProbeBeforeNextInvocation();
						Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleQueryPipelineFaultInSsaProxy(ex4, operationName);
						throw;
					}
					catch (FaultException<ExceptionDetail> ex5)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2230483u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex5.ToString());
						roundRobinLoadBalancerContext.ProbeBeforeNextInvocation();
						throw;
					}
					catch (CommunicationException ex6)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1668238u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex6.ToString());
						FailEndpoint(roundRobinLoadBalancerContext, Microsoft.Office.Server.Search.Query.FailureCategory.ServerFailure, operationName, "Operation sent to IMS failed: Resource saturation, try again later.");
						continue;
					}
					catch (Exception ex7)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(643599u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::{0}--Error occured: {1}", operationName, ex7.ToString());
						FailEndpoint(roundRobinLoadBalancerContext, Microsoft.Office.Server.Search.Query.FailureCategory.ServerFailure, operationName, ex7.Message);
						continue;
					}
					finally
					{
						channel?.Abort();
					}
				}
			}
			finally
			{
				roundRobinLoadBalancerContext?.EndOperation();
				if (clientSettings.QueryPerformanceCounterManager != null)
				{
					clientSettings.QueryPerformanceCounterManager.QueryDirectProbeAndExecuteDone(callAndProbeState2, callAndProbeState);
				}
			}
			throw new CommunicationObjectAbortedException("Operation was aborted because client is shutting down");
		}

		private void FailEndpoint(RoundRobinLoadBalancerContext loadBalancerContext, Microsoft.Office.Server.Search.Query.FailureCategory failureCategory, string operationName, string failMessage)
		{
			if (loadBalancerContext != null)
			{
				loadBalancerContext.ProbeBeforeNextInvocation();
				loadBalancerContext.Status = LoadBalancerStatus.Failed;
				ImsEvents.SendQueryProcessingComponentFailedEvent((loadBalancerContext.EndpointAddress == null) ? string.Empty : loadBalancerContext.EndpointAddress.AbsoluteUri);
				loadBalancerContext.NextEndpoint(operationName, failMessage, failureCategory);
			}
		}

		private Microsoft.Office.Server.Search.Query.IImsService GetChannel(Uri endPoint, QueryProperties queryProperties)
		{
			EndpointAddress address = new EndpointAddress(endPoint);
			bool flag = false;
			if (queryProperties != null)
			{
				object value = false;
				if (queryProperties.TryGetValue("SearchAllTenantContent", out value))
				{
					if (value is bool)
					{
						flag = (bool)value;
					}
					else
					{
						queryProperties["SearchAllTenantContent"] = false;
					}
				}
			}
			DateTime now = DateTime.Now;
			Microsoft.Office.Server.Search.Query.IImsService result;
			try
			{
				ChannelFactory<Microsoft.Office.Server.Search.Query.IImsService> channelFactory = ChannelFactory;
				if (channelFactory == null)
				{
					return null;
				}
				result = ((!flag) ? channelFactory.CreateChannelActingAsLoggedOnUser(address) : channelFactory.CreateChannelAsProcess(address));
				channelFactoryRetries = 0;
			}
			catch (Exception)
			{
				lock (channelFactoryLock)
				{
					this.channelFactory = null;
				}
				throw;
			}
			DateTime now2 = DateTime.Now;
			double totalMilliseconds = (now2 - now).TotalMilliseconds;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1112153u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ims::GetChannel--Channel Creation time: {0}", totalMilliseconds.ToString());
			if (clientSettings.QueryPerformanceCounterManager != null && totalMilliseconds > 450.0)
			{
				clientSettings.QueryPerformanceCounterManager.RecordFailure(Microsoft.Office.Server.Search.Query.FailureCategory.ChannelFailure, consecutiveEndpointFailure: false);
			}
			return result;
		}

		protected override void ReleaseManagedResources()
		{
			ChannelFactory<Microsoft.Office.Server.Search.Query.IImsService> channelFactory;
			lock (channelFactoryLock)
			{
				shuttingDown = true;
				channelFactory = this.channelFactory;
				this.channelFactory = null;
			}
			if (channelFactory != null)
			{
				try
				{
					channelFactory.Abort();
				}
				catch (CommunicationException)
				{
				}
			}
		}
	}

	internal const string FarmLabelPropertyName = "FarmLabel";

	private const string RelativeInstallPath = "WebServices\\SearchService";

	private const string ResetCounterParameterName = "ResetCounter";

	private const int CrawlStoreResetPartitionAction = 92;

	private const string TimeStampColumnName = "TimeStamp";

	private const string FullScheduleInfoColumnName = "FullScheduleInfo";

	private const string IncrementalScheduleInfoColumnName = "IncrementalScheduleInfo";

	private const string ContinuousCrawlIntervalColumnName = "ContinuousCrawlInterval";

	private const string ContentSourceIdColumnName = "ContentSourceID";

	private const string ContinuousCrawlStatusColumnName = "ContinuousCrawlStatus";

	private const int MinimumMinimumPartialQueryTimeout = 500;

	private const int SlowChannelCreation = 450;

	private const int allowedMaxQueryLength = 20480;

	private const int allowedMaxRowLimit = 10000;

	private const int allowedMaxRowLimitSp14 = 10000;

	private const string MonitoringObjectKey = "Monitoring_7F19A5D194F942e6A9856FCFD6EE6F63";

	private static BihConsumerInterop.BihConsumerRetail bihConsumer = new BihConsumerInterop.BihConsumerRetail(string.Empty, "SearchServiceApplication");

	[Persisted]
	private bool queryGraph = true;

	[Persisted]
	private bool cloudIndex;

	[Persisted]
	private bool needsReset;

	[Persisted]
	private bool needsResume;

	[Persisted]
	private bool needsStoreInAdminDB;

	[Persisted]
	private Guid searchAdminDatabaseId;

	[Persisted]
	private Guid searchSettingsDatabaseId;

	[Persisted]
	private bool failedToDecryptDefaultContentAccessPassword;

	[Persisted]
	private bool failedToDecryptCrawlRulePassword;

	[Persisted]
	private string applicationName;

	[Persisted]
	private Guid upgradedCrawlStoreDatabaseId;

	[Persisted]
	private Guid upgradedAnalyticsReportingStoreDatabaseId;

	[Persisted]
	private Guid upgradedLinksStoreDatabaseId;

	[Persisted]
	private BackupRestoreStatus brStatus;

	[Persisted]
	private SPEncryptedString crawlAccountMasterKey;

	[Persisted]
	private bool shouldSetupOOBPeopleCrawl;

	[Persisted]
	private bool alertsEnabled = true;

	[Persisted]
	private string alertNotificationFormat;

	[Persisted]
	private int alertNotificationQuota = 10;

	[Persisted]
	private int backupComponentsCount;

	[Persisted]
	private int backupTopologyComponentsCount;

	[Persisted]
	private int alertNotificationFormatVersion;

	[Obsolete("Only used to track the value left over from previous versions.")]
	[Persisted]
	private string indexLocation;

	[Persisted]
	private List<string> automaticallyCreatedStartAddresses;

	[Persisted]
	private List<string> queryAccessList;

	[Persisted]
	private string nextDatabaseCleanup;

	[Persisted]
	private bool diacriticSensitive;

	[Persisted]
	private bool hitHighLightingEnabled = true;

	[Persisted]
	private bool verboseQueryMonitoring;

	[Persisted]
	private bool verboseSubFlowTiming;

	[Persisted]
	private List<int> qp_PluggableSecurityTrimmerIds;

	[Persisted]
	private List<string> qp_PluggableSecurityTrimmerTypeNames;

	[Persisted]
	private List<string> qp_PluggableSecurityTrimmerProperties;

	[Persisted]
	private List<bool> qp_PluggableSecurityTrimmerIsPrePhase;

	[Persisted]
	private byte[] tripleDESKey;

	[Persisted]
	private SPEncryptedString aesEncryptionKey;

	[Persisted]
	private bool querySuggestionsEnabled = true;

	[Persisted]
	private bool personalQuerySuggestionsEnabled = true;

	[Persisted]
	private string searchCenterUrl;

	[Persisted]
	private string sharedSearchBoxSettings;

	[Persisted]
	private int headQueryFrequencyThreshold = 3;

	[Persisted]
	private int minutesBeforeAbortingUpgradeSiteSettings = 10;

	[Persisted]
	private int minutesBeforeAbandoningQueryComponent = 60;

	[Persisted]
	private int minimumReadyQueryComponentsPerPartition = 2;

	[Persisted]
	private Microsoft.Office.Server.Search.Query.SearchProvider defaultSearchProvider = Microsoft.Office.Server.Search.Query.SearchProvider.SharepointSearch;

	[Persisted]
	private List<Guid> farmIdsForAlerts;

	[Persisted]
	private uint crawlLogCleanupIntervalInDays = 90u;

	[Persisted]
	private bool nameNormalizationEnabled;

	[Persisted]
	private int nameNormalizationPreferredNamePID = 19;

	[Persisted]
	private DateTime lastQLogCleanupTime = DateTime.MinValue;

	[Persisted]
	private DateTime lastPatchBasePageImpressionsTime = DateTime.MinValue;

	[Persisted]
	private int defaultQueryTimeout = 15000;

	[Persisted]
	private int maxQueryTimeout = 60000;

	[Persisted]
	private int minimumPartialQueryTimeout = 1200;

	[Persisted]
	private int maxKeywordQueryTextLength = 4096;

	[Persisted]
	private int discoveryMaxKeywordQueryTextLength = 16384;

	[Persisted]
	private int discoveryMaxRowLimit = 10000;

	[Persisted]
	private int maxRowLimit = 500;

	[Persisted]
	private int maxRankingModels = 1000;

	[Persisted]
	private int probeTimeout;

	[Persisted]
	private int probeInterval;

	[Persisted]
	private int dynamicGroupsLimit;

	[Persisted]
	private int dynamicGroupsCacheSize;

	[Persisted]
	private int dynamicGroupsCacheTime;

	[Persisted]
	private BackupCleanupStatus backupCleanupStatus;

	[Persisted]
	private bool allowQueryDebugMode;

	[Persisted]
	private bool allowPartialResults;

	[Persisted]
	private bool disablePreviewMetadataSubmission;

	[Persisted]
	private string searchContentServiceEndpoint;

	[Persisted]
	private bool sharedServiceMonitoringEnabled;

	[Persisted]
	private int sharedServiceMonitoringInterval = 3600;

	[Persisted]
	private Guid sharedServiceMonitoringTenant = Guid.Empty;

	[Persisted]
	private bool useSearchSettingDbForLanguageResources;

	[Persisted]
	private string cp_ContentProcessingEnrichmentServiceEndpoint;

	[Persisted]
	private List<string> cp_ContentProcessingEnrichmentServiceInputFields;

	[Persisted]
	private List<string> cp_ContentProcessingEnrichmentServiceOutputFields;

	[Persisted]
	private List<string> cp_ContentProcessingEnrichmentServiceHiddenFields;

	[Persisted]
	private List<string> cp_ContentProcessingEnrichmentServiceReadOnlyFields;

	[Persisted]
	private int cp_ContentProcessingEnrichmentServiceTimeout;

	[Persisted]
	private int cp_ContentProcessingEnrichmentServiceMaxFieldSize;

	[Persisted]
	private int cp_ContentProcessingEnrichmentServiceMaxRecordSize;

	[Persisted]
	private string cp_ContentProcessingEnrichmentServiceTrigger;

	[Persisted]
	private FailureMode cp_ContentProcessingEnrichmentServiceFailureMode;

	[Persisted]
	private bool cp_ContentProcessingEnrichmentServiceDebugMode;

	[Persisted]
	private bool cp_ContentProcessingEnrichmentServiceSendRawData;

	[Persisted]
	private int cp_ContentProcessingEnrichmentServiceMaxRawDataSize;

	private Scopes scopes;

	private Microsoft.Office.Server.Search.Administration.SearchApi searchApi;

	private Microsoft.Office.Server.Search.Administration.SearchApi settingsSearchApi;

	private Microsoft.Office.Server.Search.Administration.ConsumerCollection consumers;

	private bool isSupportedTopologyInitialized;

	private bool isSupportedTopology = true;

	private object lockObject;

	private bool configOnlyRestore;

	private HashSet<BackupRestoreProperties> dirtyConfigProperties = new HashSet<BackupRestoreProperties>();

	private List<string> shadow_AutomaticallyCreatedStartAddresses;

	private List<string> shadow_QueryAccessList;

	private List<int> shadow_qp_PluggableSecurityTrimmerIds;

	private List<string> shadow_qp_PluggableSecurityTrimmerTypeNames;

	private List<string> shadow_qp_PluggableSecurityTrimmerProperties;

	private List<bool> shadow_qp_PluggableSecurityTrimmerIsPrePhase;

	private List<Guid> shadow_FarmIdsForAlerts;

	private List<Microsoft.Office.Server.Search.Administration.SearchSetting> searchSettings;

	private QueryLogSettings queryLogSettings;

	private Microsoft.Office.Server.Search.Administration.IdNameMapping clientTypeMap;

	private Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings saSettings;

	private Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager m_queryPerformanceCounterManager;

	internal Microsoft.Office.Server.Search.Administration.StringSearchSetting ImsQueryInternalUri;

	private object systemManagerLocationsLock = new object();

	private Lease systemManagerLease;

	private List<Uri> systemManagerLocations;

	internal AdminComponent adminComponent;

	[Persisted]
	private int appState;

	private CrawlStoreCollection crawlStores;

	private LinksStoreCollection linksStores;

	private CrawlComponentCollection crawlComponents;

	private AnalyticsReportingStoreCollection analyticsReportingStores;

	private _ImsQueryInternalType imsQueryInternal;

	[Persisted]
	private bool _EnableIMS = true;

	private Microsoft.Office.Server.Search.Administration.ScopesDatabase scopesDatabase;

	private ISchemaOperations schemaOperations;

	private AnalyticsServiceApplication analyticsServiceApplicationImpl;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private List<SearchAnalyticsReportingDatabase> analyticsReportingDatabases = new List<SearchAnalyticsReportingDatabase>();

	private Dictionary<string, QueryAggregatorFilterType> categoryToFilterTypeMap = new Dictionary<string, QueryAggregatorFilterType>
	{
		{
			"TenantId",
			QueryAggregatorFilterType.TenantId
		},
		{
			"ApplicationType",
			QueryAggregatorFilterType.ApplicationType
		},
		{
			"ResultPageUrl",
			QueryAggregatorFilterType.ResultPageUrl
		},
		{
			"ImsFlow",
			QueryAggregatorFilterType.ImsFlow
		},
		{
			"QueryTags",
			QueryAggregatorFilterType.CustomTags
		}
	};

	private DiscoveryManager discoveryManager;

	[Persisted]
	private bool useSimpleSchemaUI;

	[Persisted]
	private bool latencyBasedQueryThrottling;

	[Persisted]
	private bool cpuBasedQueryThrottling;

	[Persisted]
	private bool loadBasedQueryThrottling;

	private ExportImportManager _packageManager;

	private static Lazy<Microsoft.Office.Server.Search.Administration.PushTenantHandler> pushTenantHandler = new Lazy<Microsoft.Office.Server.Search.Administration.PushTenantHandler>(() => new Microsoft.Office.Server.Search.Administration.PushTenantHandler(1000, 1800000));

	private Microsoft.Office.Server.Search.Administration.EmailDigest.EmailDigestHandler emailDigestHandler;

	private static readonly int DefaultEncryptionCertificateMaxAgeInDays = 365;

	private static readonly string DefaultEncryptionCertificateMaxAgePropertyName = "SearchContentService_CertificateMaxAge";

	private Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationHandler viralNotificationHandler;

	public Microsoft.Office.Server.Search.Administration.DataConsistency.DataConsistency DataConsistency => new Microsoft.Office.Server.Search.Administration.DataConsistency.DataConsistency(this);

	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceApplication_TypeName_Text);

	public Microsoft.Office.Server.Search.Query.SearchProvider DefaultSearchProvider
	{
		get
		{
			return defaultSearchProvider;
		}
		set
		{
			if (!Enum.IsDefined(typeof(Microsoft.Office.Server.Search.Query.SearchProvider), value))
			{
				throw new InvalidEnumArgumentException("value", (int)value, typeof(Microsoft.Office.Server.Search.Query.SearchProvider));
			}
			defaultSearchProvider = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.DefaultSearchProvider);
		}
	}

	public LocationConfigurationCollection LocationConfigurations
	{
		get
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ThrowIfConnectorSearchApplication(this);
			return GetLocationConfigurationsInternal(refreshCache: false);
		}
	}

	public string AlertNotificationFormat
	{
		get
		{
			return alertNotificationFormat;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			string text = value;
			text = ((text != null) ? text.Trim() : string.Empty);
			if (text.Equals(AlertNotificationFormat, StringComparison.InvariantCultureIgnoreCase))
			{
				return;
			}
			if (text.Length > 0)
			{
				XslCompiledTransform xslCompiledTransform = new XslCompiledTransform();
				try
				{
					using XmlReader stylesheet = XmlReader.Create(new StringReader(text));
					xslCompiledTransform.Load(stylesheet, new XsltSettings(), null);
				}
				catch (Exception ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendExceptionTag(1684747364u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, ex, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_CustomAlertsXslLoadFailed_Error));
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_CustomAlertsXslLoadFailed_Error), ex);
				}
			}
			alertNotificationFormat = text;
			dirtyConfigProperties.Add(BackupRestoreProperties.AlertNotificationFormat);
			alertNotificationFormatVersion = alertNotificationFormatVersion % int.MaxValue + 1;
			dirtyConfigProperties.Add(BackupRestoreProperties.AlertNotificationFormatVersion);
		}
	}

	[Obsolete("QueryLoggingEnabled is obsolete. Use QueryLogSettings instead")]
	public bool QueryLoggingEnabled
	{
		get
		{
			return QueryLogSettings.QLogEnabled;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			QueryLogSettings.QLogEnabled = value;
		}
	}

	public bool CloudIndex
	{
		get
		{
			return cloudIndex;
		}
		private set
		{
			cloudIndex = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.CloudIndex);
		}
	}

	public bool QuerySuggestionsEnabled
	{
		get
		{
			return querySuggestionsEnabled;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			querySuggestionsEnabled = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.QuerySuggestionsEnabled);
		}
	}

	public bool PersonalQuerySuggestionsEnabled
	{
		get
		{
			return personalQuerySuggestionsEnabled;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			personalQuerySuggestionsEnabled = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.PersonalQuerySuggestionsEnabled);
		}
	}

	public string SearchCenterUrl
	{
		get
		{
			return searchCenterUrl;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1922384u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Setting SearchCenterUrl property to '{0}' on application '{1}'...", value, DisplayName);
			searchCenterUrl = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.SearchCenterUrl);
		}
	}

	public string SharedSearchBoxSettings
	{
		get
		{
			return sharedSearchBoxSettings;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1922385u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Setting SharedSearchBoxSettings property to '{0}' on application '{1}'...", value, DisplayName);
			sharedSearchBoxSettings = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.SharedSearchBoxSettings);
		}
	}

	public int HeadQueryFrequencyThreshold
	{
		get
		{
			return headQueryFrequencyThreshold;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			headQueryFrequencyThreshold = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.HeadQueryFrequencyThreshold);
		}
	}

	public bool NameNormalizationEnabled
	{
		get
		{
			return nameNormalizationEnabled;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			nameNormalizationEnabled = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.NameNormalizationEnabled);
		}
	}

	public int NameNormalizationPreferredNamePID
	{
		get
		{
			return nameNormalizationPreferredNamePID;
		}
		set
		{
			nameNormalizationPreferredNamePID = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.NameNormalizationPreferredNamePID);
		}
	}

	public string SearchContentServiceEndpoint
	{
		get
		{
			return searchContentServiceEndpoint;
		}
		set
		{
			searchContentServiceEndpoint = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.SearchContentServiceEndpoint);
		}
	}

	public bool SharedServiceMonitoringEnabled
	{
		get
		{
			return sharedServiceMonitoringEnabled;
		}
		set
		{
			sharedServiceMonitoringEnabled = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.SharedServiceMonitoringEnabled);
		}
	}

	public int SharedServiceMonitoringInterval
	{
		get
		{
			return sharedServiceMonitoringInterval;
		}
		set
		{
			sharedServiceMonitoringInterval = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.SharedServiceMonitoringInterval);
		}
	}

	public Guid SharedServiceMonitoringTenant
	{
		get
		{
			return sharedServiceMonitoringTenant;
		}
		set
		{
			sharedServiceMonitoringTenant = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.SharedServiceMonitoringTenant);
		}
	}

	public QueryLogSettings QueryLogSettings
	{
		get
		{
			if (queryLogSettings == null)
			{
				lock (LockObject)
				{
					if (queryLogSettings == null)
					{
						queryLogSettings = new QueryLogSettings(this);
					}
				}
			}
			return queryLogSettings;
		}
	}

	internal QueryLogSettings QueryLogSettingsValue
	{
		get
		{
			return queryLogSettings;
		}
		set
		{
			queryLogSettings = value;
		}
	}

	internal Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings SearchAnalyticsSettings
	{
		get
		{
			if (saSettings == null)
			{
				lock (LockObject)
				{
					if (saSettings == null)
					{
						saSettings = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings(this);
					}
				}
			}
			return saSettings;
		}
	}

	internal Microsoft.Office.Server.Search.Analytics.SearchAnalyticsSettings SearchAnalyticsSettingsValue
	{
		get
		{
			return saSettings;
		}
		set
		{
			saSettings = value;
		}
	}

	public bool DiacriticSensitive
	{
		get
		{
			return diacriticSensitive;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			if (value != diacriticSensitive)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747365u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing the DiacriticSensitive property to '{0}' on application '{1}'...", value.ToString(), DisplayName);
				diacriticSensitive = value;
				dirtyConfigProperties.Add(BackupRestoreProperties.DiacriticSensitive);
			}
		}
	}

	public bool VerboseQueryMonitoring
	{
		get
		{
			return verboseQueryMonitoring;
		}
		set
		{
			if (value != verboseQueryMonitoring)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747366u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing value of VerboseQueryMonitoring from '{0}' to '{1}'", verboseQueryMonitoring.ToString(), value.ToString());
				verboseQueryMonitoring = value;
				dirtyConfigProperties.Add(BackupRestoreProperties.VerboseQueryMonitoring);
			}
		}
	}

	public bool VerboseSubFlowTiming
	{
		get
		{
			return verboseSubFlowTiming;
		}
		set
		{
			if (value != verboseSubFlowTiming)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101665u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing value of VerboseSubFlowTiming from '{0}' to '{1}'", verboseSubFlowTiming.ToString(), value.ToString());
				verboseSubFlowTiming = value;
				dirtyConfigProperties.Add(BackupRestoreProperties.VerboseSubFlowTiming);
			}
		}
	}

	public string ApplicationName => applicationName;

	public SearchAdminDatabase SearchAdminDatabase
	{
		get
		{
			if (searchAdminDatabaseId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(searchAdminDatabaseId) as SearchAdminDatabase;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			SearchAdminDatabase searchAdminDatabase = SearchAdminDatabase;
			if (searchAdminDatabase != null)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateDatabaseMove(this, searchAdminDatabase, value);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747367u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application '{0}': Changing the Search Admin database from '{1}' ('{2}') to '{3}' ('{4}').", base.Name, (!(searchAdminDatabase == null)) ? searchAdminDatabase.Name : ((searchAdminDatabaseId == Guid.Empty) ? "none" : "no match for this id"), (searchAdminDatabaseId == Guid.Empty) ? "none" : searchAdminDatabaseId.ToString(), (value == null) ? "none" : value.Name, (value == null) ? "none" : value.Id.ToString());
			searchApi = null;
			settingsSearchApi = null;
			UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Update : Updates searchAdminDatabaseId.", delegate
			{
				searchAdminDatabaseId = value.Id;
				Update();
			}, delegate
			{
				SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
				searchServiceApplication.searchAdminDatabaseId = value.Id;
				searchServiceApplication.Update();
			}, 3);
		}
	}

	internal SqlSession SearchSettingsStoreSqlSession
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() && SearchSettingsDatabase != null)
			{
				return SearchSettingsDatabase.SqlSession;
			}
			if (!(SearchAdminDatabase == null))
			{
				return SearchAdminDatabase.SqlSession;
			}
			return null;
		}
	}

	internal SearchSettingsDatabase SearchSettingsDatabase
	{
		get
		{
			if (searchSettingsDatabaseId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(searchSettingsDatabaseId) as SearchSettingsDatabase;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			SearchSettingsDatabase searchSettingsDatabase = SearchSettingsDatabase;
			if (searchSettingsDatabase != null)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateDatabaseMove(this, searchSettingsDatabase, value);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5793503u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application '{0}': Changing the Search Settings database from '{1}' ('{2}') to '{3}' ('{4}').", base.Name, (!(searchSettingsDatabase == null)) ? searchSettingsDatabase.Name : ((searchSettingsDatabaseId == Guid.Empty) ? "none" : "no match for this id"), (searchSettingsDatabaseId == Guid.Empty) ? "none" : searchSettingsDatabaseId.ToString(), (value == null) ? "none" : value.Name, (value == null) ? "none" : value.Id.ToString());
			UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Update : Updates searchSettingsDatabaseId.", delegate
			{
				searchSettingsDatabaseId = value.Id;
				Update();
			}, delegate
			{
				SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
				searchServiceApplication.searchSettingsDatabaseId = value.Id;
				searchServiceApplication.Update();
			}, 3);
		}
	}

	public uint CrawlLogCleanupIntervalInDays
	{
		get
		{
			return crawlLogCleanupIntervalInDays;
		}
		set
		{
			if (value < 1)
			{
				crawlLogCleanupIntervalInDays = 1u;
			}
			else
			{
				crawlLogCleanupIntervalInDays = value;
			}
		}
	}

	public int DefaultQueryTimeout
	{
		get
		{
			return defaultQueryTimeout;
		}
		set
		{
			if (value <= 0 || value > MaxQueryTimeout)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1978442u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing DefaultQueryTimeout from {0} to {1}", new object[2] { defaultQueryTimeout, value }));
			defaultQueryTimeout = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.DefaultQueryTimeout);
		}
	}

	public int MaxQueryTimeout
	{
		get
		{
			return maxQueryTimeout;
		}
		set
		{
			if (value < DefaultQueryTimeout)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1978443u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing MaxQueryTimeout from {0} to {1}", new object[2] { maxQueryTimeout, value }));
			maxQueryTimeout = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.MaxQueryTimeout);
		}
	}

	public int MinimumPartialQueryTimeout
	{
		get
		{
			return minimumPartialQueryTimeout;
		}
		set
		{
			if (value != minimumPartialQueryTimeout)
			{
				if (value >= DefaultQueryTimeout)
				{
					throw new ArgumentOutOfRangeException(string.Format(CultureInfo.InvariantCulture, "MinimumPartialQueryTimeout set to value higher than the DefaultTimeout ({0}).", new object[1] { DefaultQueryTimeout }));
				}
				if (value >= 0 && value < 500)
				{
					throw new ArgumentOutOfRangeException(string.Format(CultureInfo.InvariantCulture, "The lowest allowed value for MinimumPartialQueryTimeout is {0}.", new object[1] { 500 }));
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4208022u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing MinimumPartialQueryTimeout from {0} to {1}.", new object[2] { minimumPartialQueryTimeout, value }));
				minimumPartialQueryTimeout = value;
				dirtyConfigProperties.Add(BackupRestoreProperties.MinimumPartialQueryTimeout);
			}
			else
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4208023u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, $"Ignoring redundant request to set MinimumPartialQueryTimeout to {value}.");
			}
		}
	}

	public int MaxKeywordQueryTextLength
	{
		get
		{
			return maxKeywordQueryTextLength;
		}
		set
		{
			if (value <= 0 || value > 20480)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1978444u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing MaxKeywordQueryTextLength from {0} to {1}", new object[2] { maxKeywordQueryTextLength, value }));
			maxKeywordQueryTextLength = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.MaxKeywordQueryTextLength);
		}
	}

	public int DiscoveryMaxKeywordQueryTextLength
	{
		get
		{
			return discoveryMaxKeywordQueryTextLength;
		}
		set
		{
			if (value <= 0 || value > 20480)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2229141u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing DiscoveryMaxKeywordQueryTextLength from {0} to {1}", new object[2] { discoveryMaxKeywordQueryTextLength, value }));
			discoveryMaxKeywordQueryTextLength = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.DiscoveryMaxKeywordQueryTextLength);
		}
	}

	public int DiscoveryMaxRowLimit
	{
		get
		{
			return discoveryMaxRowLimit;
		}
		set
		{
			if (value <= 0 || value > 10000)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2471692u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing DiscoveryMaxRowLimit from {0} to {1}", new object[2] { discoveryMaxRowLimit, value }));
			discoveryMaxRowLimit = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.DiscoveryMaxRowLimit);
		}
	}

	public int MaxRowLimit
	{
		get
		{
			return maxRowLimit;
		}
		set
		{
			if (value <= 0 || value > 10000)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2495005u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing MaxRowLimit from {0} to {1}", new object[2] { maxRowLimit, value }));
			maxRowLimit = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.MaxRowLimit);
		}
	}

	public int MaxRankingModels
	{
		get
		{
			return maxRankingModels;
		}
		set
		{
			if (value <= 0 || value > 1000)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209414u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing MaxRankingModels from {0} to {1}", new object[2] { maxRankingModels, value }));
			maxRankingModels = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.MaxRankingModels);
		}
	}

	public bool AllowQueryDebugMode
	{
		get
		{
			return allowQueryDebugMode;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488349u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing AllowQueryDebugMode from {0} to {1}", new object[2] { allowQueryDebugMode, value }));
			allowQueryDebugMode = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.AllowQueryDebugMode);
		}
	}

	public bool AllowPartialResults
	{
		get
		{
			return allowPartialResults;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(0u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing AllowPartialResults from {0} to {1}", new object[2] { allowPartialResults, value }));
			allowPartialResults = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.AllowPartialResults);
		}
	}

	public bool UseSearchSettingDbForLanguageResources
	{
		get
		{
			return useSearchSettingDbForLanguageResources;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(8742300u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing UseSearchSettingDbForLanguageResources from {0} to {1}", new object[2] { useSearchSettingDbForLanguageResources, value }));
			useSearchSettingDbForLanguageResources = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.UseSearchSettingDbForLanguageResources);
		}
	}

	public bool DisablePreviewMetadataSubmission
	{
		get
		{
			return disablePreviewMetadataSubmission;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5285840u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Changing DisablePreviewMetadataSubmission from {0} to {1}", new object[2] { disablePreviewMetadataSubmission, value }));
			disablePreviewMetadataSubmission = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.DisablePreviewMetadataSubmission);
		}
	}

	public int AllowedMaxRowLimitSp14 => 10000;

	public int ProbeTimeout
	{
		get
		{
			if (probeTimeout == 0)
			{
				probeTimeout = 500;
			}
			return probeTimeout;
		}
		set
		{
			probeTimeout = value;
		}
	}

	public int ProbeInterval
	{
		get
		{
			if (probeInterval == 0)
			{
				probeInterval = 15000;
			}
			return probeInterval;
		}
		set
		{
			probeInterval = value;
		}
	}

	public int DynamicGroupsLimit
	{
		get
		{
			if (dynamicGroupsLimit == 0)
			{
				dynamicGroupsLimit = 1000;
			}
			return dynamicGroupsLimit;
		}
		set
		{
			dynamicGroupsLimit = value;
		}
	}

	public int DynamicGroupsCacheSize
	{
		get
		{
			if (dynamicGroupsCacheSize == 0)
			{
				dynamicGroupsCacheSize = 9000;
			}
			return dynamicGroupsCacheSize;
		}
		set
		{
			dynamicGroupsCacheSize = value;
		}
	}

	public int DynamicGroupsCacheTime
	{
		get
		{
			if (dynamicGroupsCacheTime == 0)
			{
				dynamicGroupsCacheTime = 900;
			}
			return dynamicGroupsCacheTime;
		}
		set
		{
			dynamicGroupsCacheTime = value;
		}
	}

	internal SearchService SearchService => SearchService.GetService(base.Farm);

	internal static ReadOnlyCollection<SearchServiceApplication> LocalSearchServiceApplications
	{
		get
		{
			List<SearchServiceApplication> list = new List<SearchServiceApplication>();
			foreach (SPServiceApplication searchApplication in SearchService.Local.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (!(searchServiceApplication == null))
				{
					list.Add(searchServiceApplication);
				}
			}
			return new ReadOnlyCollection<SearchServiceApplication>(list);
		}
	}

	internal int BackupTopologyComponentsCount => backupTopologyComponentsCount;

	internal List<int> PluggableSecurityTrimmerIds
	{
		get
		{
			if (qp_PluggableSecurityTrimmerIds == null)
			{
				lock (LockObject)
				{
					if (qp_PluggableSecurityTrimmerIds == null)
					{
						qp_PluggableSecurityTrimmerIds = new List<int>();
					}
				}
			}
			if (shadow_qp_PluggableSecurityTrimmerIds == null)
			{
				CopyList(qp_PluggableSecurityTrimmerIds, ref shadow_qp_PluggableSecurityTrimmerIds);
			}
			return qp_PluggableSecurityTrimmerIds;
		}
		set
		{
			qp_PluggableSecurityTrimmerIds = value;
		}
	}

	internal List<string> PluggableSecurityTrimmerTypeNames
	{
		get
		{
			if (qp_PluggableSecurityTrimmerTypeNames == null)
			{
				lock (LockObject)
				{
					if (qp_PluggableSecurityTrimmerTypeNames == null)
					{
						qp_PluggableSecurityTrimmerTypeNames = new List<string>();
					}
				}
			}
			if (shadow_qp_PluggableSecurityTrimmerTypeNames == null)
			{
				CopyList(qp_PluggableSecurityTrimmerTypeNames, ref shadow_qp_PluggableSecurityTrimmerTypeNames);
			}
			return qp_PluggableSecurityTrimmerTypeNames;
		}
		set
		{
			qp_PluggableSecurityTrimmerTypeNames = value;
		}
	}

	internal List<string> PluggableSecurityTrimmerProperties
	{
		get
		{
			if (qp_PluggableSecurityTrimmerProperties == null)
			{
				lock (LockObject)
				{
					if (qp_PluggableSecurityTrimmerProperties == null)
					{
						qp_PluggableSecurityTrimmerProperties = new List<string>();
					}
				}
			}
			if (shadow_qp_PluggableSecurityTrimmerProperties == null)
			{
				CopyList(qp_PluggableSecurityTrimmerProperties, ref shadow_qp_PluggableSecurityTrimmerProperties);
			}
			return qp_PluggableSecurityTrimmerProperties;
		}
		set
		{
			qp_PluggableSecurityTrimmerProperties = value;
		}
	}

	internal List<bool> PluggableSecurityTrimmerIsPrePhase
	{
		get
		{
			if (qp_PluggableSecurityTrimmerIsPrePhase == null)
			{
				lock (LockObject)
				{
					if (qp_PluggableSecurityTrimmerIsPrePhase == null)
					{
						qp_PluggableSecurityTrimmerIsPrePhase = new List<bool>();
					}
				}
			}
			if (shadow_qp_PluggableSecurityTrimmerIsPrePhase == null)
			{
				CopyList(qp_PluggableSecurityTrimmerIsPrePhase, ref shadow_qp_PluggableSecurityTrimmerIsPrePhase);
			}
			if (EnumerableHelper.Count(qp_PluggableSecurityTrimmerIsPrePhase) != EnumerableHelper.Count(qp_PluggableSecurityTrimmerTypeNames))
			{
				for (int i = 0; i < EnumerableHelper.Count(qp_PluggableSecurityTrimmerTypeNames); i++)
				{
					qp_PluggableSecurityTrimmerIsPrePhase.Add(item: false);
				}
			}
			return qp_PluggableSecurityTrimmerIsPrePhase;
		}
		set
		{
			qp_PluggableSecurityTrimmerIsPrePhase = value;
		}
	}

	internal string ContentProcessingEnrichmentServiceEndpoint
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceEndpoint;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceEndpoint = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceEndpoint);
		}
	}

	internal string ContentProcessingEnrichmentServiceTrigger
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceTrigger;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceTrigger = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceTrigger);
		}
	}

	internal int ContentProcessingEnrichmentServiceTimeout
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceTimeout;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceTimeout = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceTimeout);
		}
	}

	internal List<string> ContentProcessingEnrichmentServiceInputFields
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceInputFields;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceInputFields = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceInputFields);
		}
	}

	internal List<string> ContentProcessingEnrichmentServiceOutputFields
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceOutputFields;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceOutputFields = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceOutputFields);
		}
	}

	internal List<string> ContentProcessingEnrichmentServiceHiddenFields
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceHiddenFields;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceHiddenFields = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceHiddenFields);
		}
	}

	internal List<string> ContentProcessingEnrichmentServiceReadOnlyFields
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceReadOnlyFields;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceReadOnlyFields = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceReadOnlyFields);
		}
	}

	internal int ContentProcessingEnrichmentServiceMaxFieldSize
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceMaxFieldSize;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceMaxFieldSize = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxFieldSize);
		}
	}

	internal int ContentProcessingEnrichmentServiceMaxRecordSize
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceMaxRecordSize;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceMaxRecordSize = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxRecordSize);
		}
	}

	internal FailureMode ContentProcessingEnrichmentServiceFailureMode
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceFailureMode;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceFailureMode = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceFailureMode);
		}
	}

	internal bool ContentProcessingEnrichmentServiceDebugMode
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceDebugMode;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceDebugMode = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceDebugMode);
		}
	}

	internal bool ContentProcessingEnrichmentServiceSendRawData
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceSendRawData;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceSendRawData = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceSendRawData);
		}
	}

	internal int ContentProcessingEnrichmentServiceMaxRawDataSize
	{
		get
		{
			return cp_ContentProcessingEnrichmentServiceMaxRawDataSize;
		}
		set
		{
			cp_ContentProcessingEnrichmentServiceMaxRawDataSize = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxRawDataSize);
		}
	}

	internal bool IsConfigurationOnline
	{
		get
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747368u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "IsConfigurationOnline: SearchServiceApplication '{0}' status is '{1}'. Search admin database status is '{2}'.", base.Name, base.Status.ToString(), (SearchAdminDatabase == null) ? "none" : SearchAdminDatabase.Status.ToString());
			if (base.Status == SPObjectStatus.Online && SearchAdminDatabase != null && SearchAdminDatabase.Status == SPObjectStatus.Online)
			{
				return true;
			}
			return false;
		}
	}

	internal bool IsAdminDBOnline
	{
		get
		{
			bool flag = false;
			if (SearchAdminDatabase != null && SearchAdminDatabase.Status == SPObjectStatus.Online)
			{
				flag = true;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640946u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, flag ? Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx : Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "IsAdminDBOnline: the status of search admin database on SearchServiceApplication '{0}' is '{1}'.", base.Name, (SearchAdminDatabase == null) ? "none" : SearchAdminDatabase.Status.ToString());
			return flag;
		}
	}

	[Obsolete("Only used to track the value left over from previous versions.")]
	internal string IndexLocation
	{
		get
		{
			if (indexLocation == null || indexLocation.Trim().Length == 0)
			{
				return null;
			}
			return indexLocation.Trim().TrimEnd('\\');
		}
	}

	public bool AlertsEnabled
	{
		get
		{
			return alertsEnabled;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			if (value != alertsEnabled)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747369u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing value of AlertsEnabled from '{0}' to '{1}'", alertsEnabled.ToString(), value.ToString());
				alertsEnabled = value;
				dirtyConfigProperties.Add(BackupRestoreProperties.AlertsEnabled);
			}
		}
	}

	public List<Guid> FarmIdsForAlerts
	{
		get
		{
			lock (LockObject)
			{
				if (farmIdsForAlerts == null)
				{
					return null;
				}
				if (shadow_FarmIdsForAlerts == null)
				{
					CopyList(farmIdsForAlerts, ref shadow_FarmIdsForAlerts);
				}
				return new List<Guid>(farmIdsForAlerts);
			}
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			if (value == null || value.Count == 0)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640947u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SetFarmIdsForAlerts: Clearing the FarmIdsForAlerts by setting it to Null.");
				lock (LockObject)
				{
					farmIdsForAlerts = null;
					return;
				}
			}
			List<Guid> list = new List<Guid>();
			foreach (Guid item in value)
			{
				if (!(item == Guid.Empty))
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640948u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "SetFarmIdsForAlerts: Adding the farm id {0} to the list of FarmIdsForAlerts.", new object[1] { item.ToString() }));
					list.Add(item);
				}
			}
			lock (LockObject)
			{
				farmIdsForAlerts = list;
			}
		}
	}

	public int AlertNotificationQuota
	{
		get
		{
			return alertNotificationQuota;
		}
		set
		{
			DemandAdministrationAccess(SPCentralAdministrationRights.Write);
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "AlertNotificationQuota", 1, 1000);
			alertNotificationQuota = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.AlertNotificationQuota);
		}
	}

	internal bool EnableHitHighlighting
	{
		get
		{
			return hitHighLightingEnabled;
		}
		set
		{
			hitHighLightingEnabled = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.EnableHitHighlighting);
		}
	}

	internal DateTime NextDatabaseCleanup
	{
		get
		{
			if (long.TryParse(nextDatabaseCleanup, out var result))
			{
				return new DateTime(result);
			}
			return DateTime.Today;
		}
		set
		{
			nextDatabaseCleanup = value.Ticks.ToString(CultureInfo.InvariantCulture);
			dirtyConfigProperties.Add(BackupRestoreProperties.NextDatabaseCleanup);
		}
	}

	[Obsolete("This method is obsolete and should not be used anywhere.", true)]
	public bool ResetAndEnableAlerts { get; set; }

	internal List<string> AutomaticallyCreatedStartAddresses
	{
		get
		{
			if (automaticallyCreatedStartAddresses == null)
			{
				lock (LockObject)
				{
					if (automaticallyCreatedStartAddresses == null)
					{
						automaticallyCreatedStartAddresses = new List<string>();
					}
				}
			}
			if (shadow_AutomaticallyCreatedStartAddresses == null)
			{
				CopyList(automaticallyCreatedStartAddresses, ref shadow_AutomaticallyCreatedStartAddresses);
			}
			return automaticallyCreatedStartAddresses;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchApi SearchApi
	{
		get
		{
			if (searchApi == null)
			{
				lock (LockObject)
				{
					if (searchApi == null)
					{
						searchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(this);
					}
				}
			}
			return searchApi;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchApi SettingsSearchApi
	{
		get
		{
			if (settingsSearchApi == null)
			{
				lock (LockObject)
				{
					if (settingsSearchApi == null)
					{
						settingsSearchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(ApplicationName, SearchAdminDatabaseConnectionString);
					}
				}
			}
			return settingsSearchApi;
		}
	}

	public bool QueryGraph
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				return queryGraph;
			}
			if (queryGraph)
			{
				queryGraph = false;
			}
			return false;
		}
		set
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				queryGraph = value;
				Update();
				return;
			}
			queryGraph = false;
			Update();
			throw new UnsupportedFeatureException("QueryGraph configuration is not supported in on-premise configurations.");
		}
	}

	internal bool NeedsReset
	{
		get
		{
			return needsReset;
		}
		set
		{
			if (value != needsReset)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747371u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing the NeedsReset property to '{0}' on application '{1}'{2}", value.ToString(), DisplayName, value ? " (the reset operation will also unpause the catalog)" : string.Empty);
				needsReset = value;
			}
		}
	}

	internal bool NeedsResume
	{
		get
		{
			return needsResume;
		}
		set
		{
			if (value != needsResume)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747372u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing the NeedsResume property to '{0}' on application '{1}'", value.ToString(), DisplayName);
				needsResume = value;
			}
		}
	}

	internal bool NeedsStoreInAdminDB
	{
		get
		{
			return needsStoreInAdminDB;
		}
		set
		{
			if (value != needsStoreInAdminDB)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731343482u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing the NeedsStoreInAdminDB property to '{0}' on application '{1}'", value.ToString(), DisplayName);
				needsStoreInAdminDB = value;
			}
		}
	}

	internal bool BackupIsRunning => (appState & 1) != 0;

	internal bool RestoreIsRunning => (appState & 2) != 0;

	internal bool ActiveRestoreIsRunning
	{
		get
		{
			if (RestoreIsRunning)
			{
				return brStatus != BackupRestoreStatus.RestorePostUpgrade;
			}
			return false;
		}
	}

	internal string SearchAdminDatabaseConnectionString
	{
		get
		{
			if (SearchAdminDatabase == null)
			{
				return null;
			}
			return SearchAdminDatabase.SearchDatabaseConnectionString;
		}
	}

	internal string SearchSettingsDatabaseConnectionString
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() && SearchSettingsDatabase != null)
			{
				return SearchSettingsDatabase.DatabaseConnectionString;
			}
			return SearchAdminDatabaseConnectionString;
		}
	}

	internal SearchGathererDatabase UpgradedCrawlStoreDatabase
	{
		get
		{
			if (upgradedCrawlStoreDatabaseId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(upgradedCrawlStoreDatabaseId) as SearchGathererDatabase;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747375u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application '{0}': Changing UpgradedCrawlStoreDatabase database to '{1}' ('{2}').", base.Name, (value == null) ? "none" : value.Name, (value == null) ? "none" : value.Id.ToString());
			if (value == null)
			{
				upgradedCrawlStoreDatabaseId = Guid.Empty;
			}
			else
			{
				upgradedCrawlStoreDatabaseId = value.Id;
			}
		}
	}

	internal SearchLinksDatabase UpgradedLinksStoreDatabase
	{
		get
		{
			if (upgradedLinksStoreDatabaseId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(upgradedLinksStoreDatabaseId) as SearchLinksDatabase;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1835693621u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application '{0}': Changing UpgradedLinksStoreDatabase database to '{1}' ('{2}').", base.Name, (value == null) ? "none" : value.Name, (value == null) ? "none" : value.Id.ToString());
			if (value == null)
			{
				upgradedLinksStoreDatabaseId = Guid.Empty;
			}
			else
			{
				upgradedLinksStoreDatabaseId = value.Id;
			}
		}
	}

	internal SearchAnalyticsReportingDatabase UpgradedAnalyticsReportingStoreDatabase
	{
		get
		{
			if (upgradedAnalyticsReportingStoreDatabaseId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(upgradedAnalyticsReportingStoreDatabaseId) as SearchAnalyticsReportingDatabase;
		}
		set
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1835693622u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application '{0}': Changing UpgradedAnalyticsReportingStoreDatabase database to '{1}' ('{2}').", base.Name, (value == null) ? "none" : value.Name, (value == null) ? "none" : value.Id.ToString());
			if (value == null)
			{
				upgradedAnalyticsReportingStoreDatabaseId = Guid.Empty;
			}
			else
			{
				upgradedAnalyticsReportingStoreDatabaseId = value.Id;
			}
		}
	}

	internal List<string> QueryAccessList
	{
		get
		{
			if (queryAccessList == null)
			{
				lock (LockObject)
				{
					if (queryAccessList == null)
					{
						queryAccessList = new List<string>();
					}
				}
			}
			if (shadow_QueryAccessList == null)
			{
				CopyList(queryAccessList, ref shadow_QueryAccessList);
			}
			return queryAccessList;
		}
	}

	internal bool FailedToDecryptDefaultContentAccessPassword
	{
		get
		{
			return failedToDecryptDefaultContentAccessPassword;
		}
		set
		{
			failedToDecryptDefaultContentAccessPassword = value;
		}
	}

	internal bool FailedToDecryptCrawlRulePassword
	{
		get
		{
			return failedToDecryptCrawlRulePassword;
		}
		set
		{
			failedToDecryptCrawlRulePassword = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.ConsumerCollection Consumers
	{
		get
		{
			if (consumers == null)
			{
				lock (LockObject)
				{
					if (consumers == null)
					{
						consumers = new Microsoft.Office.Server.Search.Administration.ConsumerCollection(Scopes);
					}
				}
			}
			return consumers;
		}
	}

	internal byte[] TripleDESKey => tripleDESKey;

	internal bool IsSupportedTopology
	{
		get
		{
			if (isSupportedTopologyInitialized)
			{
				return isSupportedTopology;
			}
			if (!SearchHelper.IsSearchSKU)
			{
				return InitializeIsSupportedTopology(isTopologySupported: true);
			}
			SPFarm local = SPFarm.Local;
			if (local == null)
			{
				return InitializeIsSupportedTopology(isTopologySupported: false);
			}
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMSSSKU())
			{
				return InitializeIsSupportedTopology(isTopologySupported: true);
			}
			AdminComponent adminComponent = AdminComponent;
			if (adminComponent == null)
			{
				return true;
			}
			string serverName = adminComponent.ServerName;
			if (serverName == null || serverName.Trim().Length == 0)
			{
				return true;
			}
			bool isTopologySupported = true;
			foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)CrawlComponents)
			{
				if (string.Compare(serverName, item.ServerName, StringComparison.OrdinalIgnoreCase) != 0)
				{
					isTopologySupported = false;
					break;
				}
			}
			return InitializeIsSupportedTopology(isTopologySupported);
		}
	}

	internal List<Microsoft.Office.Server.Search.Administration.SearchSetting> SearchSettings
	{
		get
		{
			if (searchSettings == null)
			{
				lock (LockObject)
				{
					if (searchSettings == null)
					{
						List<Microsoft.Office.Server.Search.Administration.SearchSetting> list = new List<Microsoft.Office.Server.Search.Administration.SearchSetting>();
						Microsoft.Office.Server.Search.Administration.SearchSetting.Initialize(this, list);
						searchSettings = list;
					}
				}
			}
			return searchSettings;
		}
	}

	internal bool ShouldSetupOOBPeopleCrawl
	{
		get
		{
			return shouldSetupOOBPeopleCrawl;
		}
		set
		{
			shouldSetupOOBPeopleCrawl = value;
		}
	}

	internal Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager QueryPerformanceCounterManager
	{
		get
		{
			if (m_queryPerformanceCounterManager == null)
			{
				m_queryPerformanceCounterManager = new Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager(GetSearchApplicationName());
			}
			return m_queryPerformanceCounterManager;
		}
	}

	public IList<Uri> SystemManagerLocations
	{
		get
		{
			Lease currentLease = null;
			lock (systemManagerLocationsLock)
			{
				if (systemManagerLease != null && !Lease.LeaseHasExpired(systemManagerLease))
				{
					return systemManagerLocations;
				}
				currentLease = systemManagerLease;
			}
			return GetSystemManagerLocationFromDb(currentLease);
		}
	}

	internal Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager SearchTopologyManager => new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager(this);

	public ISearchTopology ActiveTopology => SearchTopologyManager.ActiveTopology;

	public IEnumerable<ISearchTopology> Topologies
	{
		get
		{
			foreach (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology in SearchTopologyManager.Topologies)
			{
				yield return topology;
			}
		}
	}

	public AdminComponent AdminComponent
	{
		get
		{
			if (adminComponent == null)
			{
				lock (LockObject)
				{
					if (adminComponent == null)
					{
						adminComponent = new AdminComponent(this);
					}
				}
			}
			return adminComponent;
		}
	}

	internal int ApplicationState => appState;

	public CrawlStoreCollection CrawlStores
	{
		get
		{
			if (crawlStores == null)
			{
				lock (LockObject)
				{
					if (crawlStores == null)
					{
						crawlStores = new CrawlStoreCollection(this);
					}
				}
			}
			return crawlStores;
		}
	}

	public LinksStoreCollection LinksStores
	{
		get
		{
			if (linksStores == null)
			{
				lock (LockObject)
				{
					if (linksStores == null)
					{
						linksStores = new LinksStoreCollection(this);
					}
				}
			}
			return linksStores;
		}
	}

	public CrawlComponentCollection CrawlComponents
	{
		get
		{
			if (crawlComponents == null)
			{
				lock (LockObject)
				{
					crawlComponents = new CrawlComponentCollection(this);
				}
			}
			return crawlComponents;
		}
	}

	public AnalyticsReportingStoreCollection AnalyticsReportingStores
	{
		get
		{
			if (analyticsReportingStores == null)
			{
				lock (LockObject)
				{
					if (analyticsReportingStores == null)
					{
						analyticsReportingStores = new AnalyticsReportingStoreCollection(this);
					}
				}
			}
			return analyticsReportingStores;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchServiceApplicationMonitoring Monitoring
	{
		get
		{
			Microsoft.Office.Server.Search.Administration.SearchServiceApplicationMonitoring searchServiceApplicationMonitoring = GetChild<Microsoft.Office.Server.Search.Administration.SearchServiceApplicationMonitoring>("Monitoring_7F19A5D194F942e6A9856FCFD6EE6F63");
			if (searchServiceApplicationMonitoring == null)
			{
				lock (LockObject)
				{
					if (searchServiceApplicationMonitoring == null)
					{
						searchServiceApplicationMonitoring = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationMonitoring("Monitoring_7F19A5D194F942e6A9856FCFD6EE6F63", this);
						searchServiceApplicationMonitoring.Update();
					}
				}
			}
			return searchServiceApplicationMonitoring;
		}
	}

	internal byte[] AESEncryptionKey => GetAESEncryptionKeyByteArray(aesEncryptionKey);

	protected override SPNamedCentralAdministrationRights[] AdministrationAccessRights => new SPNamedCentralAdministrationRights[2]
	{
		SPNamedCentralAdministrationRights.FullControl,
		new SPNamedCentralAdministrationRights(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_ReadOnlyAccessRight_Label), SPCentralAdministrationRights.Read)
	};

	protected override string InstallPath
	{
		get
		{
			string text = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0").GetValue("InstallPath").ToString();
			if (!text.EndsWith("\\"))
			{
				text += "\\";
			}
			return text + "WebServices\\SearchService";
		}
	}

	public override Guid ApplicationClassId => new Guid("CB8C8742-2CDB-4b06-A6FB-A6775307CC37");

	protected override string VirtualPath => "SearchService.svc";

	public override SPAdministrationLink ManageLink => new SPAdministrationLink("/searchadministration.aspx?appid=" + base.Id);

	public override SPAdministrationLink PropertiesLink => new SPAdministrationLink("/_admin/search/TopologyAppSettings.aspx?appid=" + base.Id);

	protected override string DefaultEndpointName => "http";

	public int MinimumReadyQueryComponentsPerPartition
	{
		get
		{
			return minimumReadyQueryComponentsPerPartition;
		}
		set
		{
			minimumReadyQueryComponentsPerPartition = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.MinimumReadyQueryComponentsPerPartition);
		}
	}

	public TimeSpan TimeBeforeAbandoningQueryComponent
	{
		get
		{
			return new TimeSpan(0, minutesBeforeAbandoningQueryComponent, 0);
		}
		set
		{
			minutesBeforeAbandoningQueryComponent = (int)value.TotalMinutes;
			dirtyConfigProperties.Add(BackupRestoreProperties.MinutesBeforeAbandoningQueryComponent);
		}
	}

	internal string CrawlAccountMasterKey
	{
		get
		{
			if (crawlAccountMasterKey == null)
			{
				return null;
			}
			return SPSecureString.ToString(crawlAccountMasterKey.SecureStringValue);
		}
		set
		{
			if (value == null)
			{
				string name = "CrawlAccountMasterKey";
				if (crawlAccountMasterKey == null)
				{
					crawlAccountMasterKey = base.Farm.GetObject(name, base.Id, typeof(SPEncryptedString)) as SPEncryptedString;
				}
				if (crawlAccountMasterKey != null)
				{
					SPEncryptedString sPEncryptedString = crawlAccountMasterKey;
					crawlAccountMasterKey = null;
					Update();
					sPEncryptedString.Delete();
				}
				return;
			}
			if (crawlAccountMasterKey == null)
			{
				string name2 = "CrawlAccountMasterKey";
				crawlAccountMasterKey = base.Farm.GetObject(name2, base.Id, typeof(SPEncryptedString)) as SPEncryptedString;
				if (crawlAccountMasterKey == null)
				{
					crawlAccountMasterKey = new SPEncryptedString(name2, this, farmIsParent: false);
				}
			}
			if (!base.WasCreated)
			{
				Update();
			}
			crawlAccountMasterKey.UpdateSecureStringValue(SPSecureString.FromString(value));
			Update();
		}
	}

	internal Scopes Scopes
	{
		get
		{
			if (scopes == null)
			{
				lock (LockObject)
				{
					if (scopes == null)
					{
						scopes = new Scopes(this);
					}
				}
			}
			return scopes;
		}
	}

	internal static Collection<SPVssComponentDefinition> VssComponentList
	{
		get
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747826u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "VssComponentList being called");
			Collection<SPVssComponentDefinition> collection = new Collection<SPVssComponentDefinition>();
			Guid id = new Guid("0FF1CE16-0201-0000-0000-000000000000");
			foreach (SPServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (searchServiceApplication == null || searchServiceApplication.Status != SPObjectStatus.Online)
				{
					continue;
				}
				SearchAdminDatabase searchAdminDatabase = searchServiceApplication.SearchAdminDatabase;
				string logicalPath = searchServiceApplication.ApplicationName + "\\" + searchAdminDatabase.Id;
				SPVssComponentDefinition item = CreateVSSComponentForDB(logicalPath, "OSearch Administration Database", searchAdminDatabase);
				collection.Add(item);
				SearchSettingsDatabase searchSettingsDatabase = searchServiceApplication.SearchSettingsDatabase;
				logicalPath = searchServiceApplication.ApplicationName + "\\" + searchSettingsDatabase.Id;
				item = CreateVSSComponentForDB(logicalPath, "OSearch Settings Database", searchSettingsDatabase);
				collection.Add(item);
				foreach (CrawlStore item2 in (IEnumerable<CrawlStore>)searchServiceApplication.CrawlStores)
				{
					logicalPath = searchServiceApplication.ApplicationName + "\\" + item2.Id;
					item = CreateVSSComponentForDB(logicalPath, "OSearch Crawl Database", item2.Database);
					collection.Add(item);
				}
				foreach (AnalyticsReportingStore item3 in (IEnumerable<AnalyticsReportingStore>)searchServiceApplication.AnalyticsReportingStores)
				{
					logicalPath = searchServiceApplication.ApplicationName + "\\" + item3.Id;
					item = CreateVSSComponentForDB(logicalPath, "OSearch Analytics Reporting Database", item3.Database);
					collection.Add(item);
				}
				foreach (LinksStore item4 in (IEnumerable<LinksStore>)searchServiceApplication.LinksStores)
				{
					logicalPath = searchServiceApplication.ApplicationName + "\\" + item4.Id;
					item = CreateVSSComponentForDB(logicalPath, "OSearch Links Database", item4.Database);
					collection.Add(item);
				}
				ISearchTopology activeTopology = searchServiceApplication.ActiveTopology;
				IOrderedEnumerable<IndexComponent> orderedEnumerable = from indexComponent in activeTopology.GetComponents().OfType<IndexComponent>()
					orderby indexComponent.ServerName
					select indexComponent;
				string text = null;
				foreach (IndexComponent item5 in orderedEnumerable)
				{
					if (!(text == item5.ServerName))
					{
						text = item5.ServerName;
						logicalPath = searchServiceApplication.ApplicationName + "\\" + item5.ComponentId;
						string serverName = item5.ServerName;
						string name = "IndexComponentGroup_" + searchServiceApplication.ApplicationName;
						item = new SPVssComponentDefinition(id, serverName, logicalPath, name, "OSearch15 Content Index Catalog_" + searchServiceApplication.ApplicationName);
						collection.Add(item);
					}
				}
			}
			return collection;
		}
	}

	private IEnumerable<SearchDatabase> AllSearchDatabases
	{
		get
		{
			List<SearchDatabase> list = new List<SearchDatabase>();
			if (SearchAdminDatabase != null)
			{
				list.Add(SearchAdminDatabase);
			}
			if (SearchSettingsDatabase != null)
			{
				list.Add(SearchSettingsDatabase);
			}
			list.AddRange(from cs in CrawlStores
				select cs.Database into db
				where db != null
				select db);
			list.AddRange(from analyticsStore in AnalyticsReportingStores
				select analyticsStore.Database into db
				where db != null
				select db);
			list.AddRange(from linksStore in LinksStores
				select linksStore.Database into db
				where db != null
				select db);
			return list;
		}
	}

	private object LockObject
	{
		get
		{
			if (lockObject == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref lockObject, value, null);
			}
			return lockObject;
		}
	}

	internal DateTime LastQLogCleanupTime
	{
		get
		{
			return lastQLogCleanupTime;
		}
		set
		{
			lastQLogCleanupTime = value;
		}
	}

	internal DateTime LastPatchBasePageImpressionsTime
	{
		get
		{
			return lastPatchBasePageImpressionsTime;
		}
		set
		{
			lastPatchBasePageImpressionsTime = value;
		}
	}

	private Microsoft.Office.Server.Search.Administration.IdNameMapping ClientTypeMap
	{
		get
		{
			if (clientTypeMap == null)
			{
				clientTypeMap = new Microsoft.Office.Server.Search.Administration.IdNameMapping(this, "MSSQLogClientType");
			}
			return clientTypeMap;
		}
	}

	public bool EnableIMS
	{
		get
		{
			return _EnableIMS;
		}
		set
		{
			_EnableIMS = value;
		}
	}

	private Microsoft.Office.Server.Search.Administration.ScopesDatabase ScopesAdministrationDatabase
	{
		get
		{
			if (scopesDatabase == null)
			{
				lock (LockObject)
				{
					if (scopesDatabase == null)
					{
						scopesDatabase = new Microsoft.Office.Server.Search.Administration.ScopesDatabase(this);
					}
				}
			}
			return scopesDatabase;
		}
	}

	private Microsoft.Office.Server.Search.Administration.SpecialTermDatabase SpecialTermDatabase => new Microsoft.Office.Server.Search.Administration.SpecialTermDatabase(this);

	private Microsoft.Office.Server.Search.Administration.FederationDatabase FederationDatabase => new Microsoft.Office.Server.Search.Administration.FederationDatabase(this);

	private Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineDatabase QueryPipelineDatabase => new Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineDatabase(this);

	private Microsoft.Office.Server.Search.Administration.ResultItemTypeDatabase ResultItemTypeDatabase => new Microsoft.Office.Server.Search.Administration.ResultItemTypeDatabase(this);

	private Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager QueryRuleDatabaseManager => new Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager(this);

	internal ISchemaOperations SchemaOperations
	{
		get
		{
			if (schemaOperations == null)
			{
				lock (LockObject)
				{
					if (schemaOperations == null)
					{
						schemaOperations = new Microsoft.Office.Server.Search.Administration.SchemaOperations(CreateSchemaDatabase, this);
					}
				}
			}
			return schemaOperations;
		}
	}

	Guid Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.Id => base.Id;

	string Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.Name => base.Name;

	SPService Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.Service => base.Service;

	public FASTAdminProxy FASTAdminProxy
	{
		get
		{
			if (!IsFASTAdminEnabled)
			{
				return null;
			}
			return FASTAdminProxy.GetInstance(this);
		}
	}

	internal Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway FASTSearchGateway => Microsoft.Office.Server.Search.Query.Gateway.FASTSearchGatewayFactory.GetGatewayInstance(this);

	internal Microsoft.Office.Server.Search.Administration.UserContextManagement FASTUserContextManagement => Microsoft.Office.Server.Search.Administration.UserContextManagement.GetInstance(this);

	internal bool IsFASTAdminEnabled => !string.IsNullOrEmpty((string)FASTUserContextManagement.GetCachedSearchServiceAppProperty(FastServiceApplicationProperties.FASTSearchAdminServiceLocation));

	internal AnalyticsServiceApplication AnalyticsServiceApplicationImpl
	{
		get
		{
			if (analyticsServiceApplicationImpl == null)
			{
				lock (LockObject)
				{
					if (analyticsServiceApplicationImpl == null)
					{
						analyticsServiceApplicationImpl = new AnalyticsServiceApplication(this);
					}
				}
			}
			return analyticsServiceApplicationImpl;
		}
	}

	private AnalyticsServiceAdministration AnalyticsServiceAdministrationImpl => new AnalyticsServiceAdministration(this);

	public IEnumerable<SearchAnalyticsReportingDatabase> AnalyticsReportingDatabases => AnalyticsReportingDatabaseList;

	private List<SearchAnalyticsReportingDatabase> AnalyticsReportingDatabaseList
	{
		get
		{
			List<SearchAnalyticsReportingDatabase> list = analyticsReportingDatabases;
			if (list == null)
			{
				list = (analyticsReportingDatabases = new List<SearchAnalyticsReportingDatabase>());
			}
			return list;
		}
	}

	private DiscoveryManager DiscoveryManager
	{
		get
		{
			if (discoveryManager == null)
			{
				lock (LockObject)
				{
					if (discoveryManager == null)
					{
						discoveryManager = new DiscoveryManager(this);
					}
				}
			}
			return discoveryManager;
		}
	}

	public bool UseSimpleSchemaUI
	{
		get
		{
			return useSimpleSchemaUI;
		}
		set
		{
			useSimpleSchemaUI = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.UseSimpleSchemaUI);
		}
	}

	private Microsoft.Office.Server.Search.Query.QueryClientTypeDatabaseManager QueryClientTypeDatabaseManager => new Microsoft.Office.Server.Search.Query.QueryClientTypeDatabaseManager(this);

	private Microsoft.Office.Server.Search.Query.Throttling.QueryThrottlingDatabaseManager QueryThrottlingDatabaseManager => new Microsoft.Office.Server.Search.Query.Throttling.QueryThrottlingDatabaseManager(this);

	public bool LatencyBasedQueryThrottling
	{
		get
		{
			return latencyBasedQueryThrottling;
		}
		set
		{
			ThrowIfSPFSKU();
			ThrowIfNotSearchAdmin();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439241u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing value of LatencyBasedQueryThrottling from '{0}' to '{1}'", latencyBasedQueryThrottling.ToString(), value.ToString());
			latencyBasedQueryThrottling = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.LatencyBasedQueryThrottling);
		}
	}

	public bool CpuBasedQueryThrottling
	{
		get
		{
			return cpuBasedQueryThrottling;
		}
		set
		{
			ThrowIfSPFSKU();
			ThrowIfNotSearchAdmin();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439242u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing value of CpuBasedQueryThrottling from '{0}' to '{1}'", cpuBasedQueryThrottling.ToString(), value.ToString());
			cpuBasedQueryThrottling = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.CpuBasedQueryThrottling);
		}
	}

	public bool LoadBasedQueryThrottling
	{
		get
		{
			return loadBasedQueryThrottling;
		}
		set
		{
			ThrowIfSPFSKU();
			ThrowIfNotSearchAdmin();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439243u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing value of LoadBasedQueryThrottling from '{0}' to '{1}'", loadBasedQueryThrottling.ToString(), value.ToString());
			loadBasedQueryThrottling = value;
			dirtyConfigProperties.Add(BackupRestoreProperties.LoadBasedQueryThrottling);
		}
	}

	private ExportImportManager PackageManager
	{
		get
		{
			lock (LockObject)
			{
				if (_packageManager == null)
				{
					_packageManager = new ExportImportManager(this);
				}
			}
			return _packageManager;
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.PushTenantHandler PushTenantHandler => pushTenantHandler.Value;

	internal Microsoft.Office.Server.Search.Administration.EmailDigest.EmailDigestHandler EmailDigestHandler
	{
		get
		{
			if (emailDigestHandler == null)
			{
				emailDigestHandler = new Microsoft.Office.Server.Search.Administration.EmailDigest.EmailDigestHandler(this);
			}
			return emailDigestHandler;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationHandler ViralNotificationHandler
	{
		get
		{
			if (viralNotificationHandler == null)
			{
				viralNotificationHandler = new Microsoft.Office.Server.Search.Administration.EmailDigest.ViralNotificationHandler(this);
			}
			return viralNotificationHandler;
		}
	}

	internal static SearchServiceApplication GetApplicationByName(string applicationName)
	{
		return GetApplicationByName(applicationName, cached: false);
	}

	internal static SearchServiceApplication GetApplicationByName(string applicationName, bool cached)
	{
		SearchService local = SearchService.Local;
		SearchServiceApplication searchServiceApplication = null;
		if (local != null)
		{
			searchServiceApplication = local.SearchApplications.GetValue<SearchServiceApplication>(applicationName);
			if (searchServiceApplication == null)
			{
				foreach (SPServiceApplication searchApplication in local.SearchApplications)
				{
					SearchServiceApplication searchServiceApplication2 = searchApplication as SearchServiceApplication;
					if (searchServiceApplication2 != null && searchServiceApplication2.ApplicationName == applicationName)
					{
						searchServiceApplication = searchServiceApplication2;
						break;
					}
				}
			}
		}
		if (searchServiceApplication != null && !cached)
		{
			searchServiceApplication = searchServiceApplication.Clone() as SearchServiceApplication;
		}
		return searchServiceApplication;
	}

	internal static SearchServiceApplication GetApplication(Guid id)
	{
		return SPFarm.Local.GetObject(id) as SearchServiceApplication;
	}

	public SearchServiceApplication()
	{
		InitInternalSettingsPlacedInAdminDb();
	}

	internal SearchServiceApplication(string name, SearchQueryAndSiteSettingsService service, SPIisWebServiceApplicationPool applicationPool, SearchAdminDatabase adminDatabase, SearchSettingsDatabase searchSettingsDatabase, SPPartitionOptions partitionOptions, bool cloudIndex = false)
		: base(name, service, applicationPool)
	{
		Init(adminDatabase, searchSettingsDatabase, partitionOptions);
		CloudIndex = cloudIndex;
	}

	private void Init(SearchAdminDatabase adminDatabase, SearchSettingsDatabase searchSettingsDatabase, SPPartitionOptions partitionOptions)
	{
		applicationName = Guid.NewGuid().ToString();
		if (adminDatabase != null)
		{
			searchAdminDatabaseId = adminDatabase.Id;
		}
		if (searchSettingsDatabase != null)
		{
			searchSettingsDatabaseId = searchSettingsDatabase.Id;
		}
		NextDatabaseCleanup = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetNextDatabaseCleanupTime(14);
		base.Status = SPObjectStatus.Offline;
		SPServiceApplicationUtilities.SetPartitionOptions(this, partitionOptions);
		InitInternalSettingsPlacedInAdminDb();
		QueryPerformanceCounterManager.Initialize();
	}

	internal static SearchServiceApplication Create(string name, SearchQueryAndSiteSettingsService service, SPIisWebServiceApplicationPool applicationPool, SPIisWebServiceApplicationPool adminApplicationPool, Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters adminDBParameters, Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchSettingsDBParameters, IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> crawlStoreDBsParameters, IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> analyticsStoreDBsParameters, IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> linksStoreDBsParameters, SPPartitionOptions partitionOptions, bool cloudIndex = false)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(8761693u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating new search application.");
		SearchServiceApplication searchApp = null;
		SearchAdminDatabase searchAdminDatabase = null;
		SearchSettingsDatabase searchSettingsDatabase = null;
		List<SearchGathererDatabase> list = new List<SearchGathererDatabase>();
		List<SearchAnalyticsReportingDatabase> list2 = new List<SearchAnalyticsReportingDatabase>();
		List<SearchLinksDatabase> list3 = new List<SearchLinksDatabase>();
		try
		{
			searchAdminDatabase = SearchDatabase.CreateCleanDatabase<SearchAdminDatabase>(name, adminDBParameters);
			if (searchSettingsDBParameters != null)
			{
				searchSettingsDatabase = SearchDatabase.CreateCleanDatabase<SearchSettingsDatabase>(name, searchSettingsDBParameters);
			}
			list.AddRange(crawlStoreDBsParameters.Select((Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters databaseParameters) => SearchDatabase.CreateCleanDatabase<SearchGathererDatabase>(name, databaseParameters)));
			list2.AddRange(analyticsStoreDBsParameters.Select((Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters databaseParameters) => SearchDatabase.CreateCleanDatabase<SearchAnalyticsReportingDatabase>(name, databaseParameters)));
			list3.AddRange(linksStoreDBsParameters.Select((Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters databaseParameters) => SearchDatabase.CreateCleanDatabase<SearchLinksDatabase>(name, databaseParameters)));
			searchApp = new SearchServiceApplication(name, service, applicationPool, searchAdminDatabase, searchSettingsDatabase, partitionOptions, cloudIndex);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747315u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application '{0}' created", name);
			list.ForEach(delegate(SearchGathererDatabase crawlStoreDatabase)
			{
				searchApp.CrawlStores.Register(crawlStoreDatabase);
			});
			list3.ForEach(delegate(SearchLinksDatabase linksStoreDatabase)
			{
				searchApp.LinksStores.Register(linksStoreDatabase);
			});
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594821u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Creating empty search topology", name);
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)searchApp.SearchTopologyManager.Create();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594822u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Setting empty search topology state to Active", name);
			searchTopology.State = SearchTopologyState.Active;
			searchApp.SearchTopologyManager.Storage.StoreTopology(searchTopology);
			foreach (SearchAnalyticsReportingDatabase item in list2)
			{
				searchApp.AnalyticsReportingStores.Register(item);
				searchApp.AnalyticsReportingDatabaseList.Add(item);
			}
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747316u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application creation failed: {0}", ex.ToString());
			if (searchAdminDatabase != null)
			{
				searchAdminDatabase.CleanupDatabase();
			}
			if (searchSettingsDatabase != null)
			{
				searchSettingsDatabase.CleanupDatabase();
			}
			list.ForEach(delegate(SearchGathererDatabase database)
			{
				database.CleanupDatabase();
			});
			list3.ForEach(delegate(SearchLinksDatabase database)
			{
				database.CleanupDatabase();
			});
			list2.ForEach(delegate(SearchAnalyticsReportingDatabase database)
			{
				database.CleanupDatabase();
			});
			if (searchApp != null)
			{
				try
				{
					searchApp.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			throw ex.PreserveStackTrace();
		}
		searchApp.Update();
		searchApp.CreateLinkListForApplication();
		searchApp.AddServiceEndpoint("http", SPIisWebServiceBindingType.Http);
		searchApp.AddServiceEndpoint("https", SPIisWebServiceBindingType.Https, "");
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService.EnsureApplication(searchApp, adminApplicationPool);
		searchApp.InitPageImpressionPartitionInfo();
		searchApp.ProvisionClientTypeMappings();
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			searchApp.ProvisionThrottlingSettings();
		}
		searchApp.InitSearchAnalyticsPartitionInfo();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(8761694u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search application '{0}' has been created.", name);
		return searchApp;
	}

	internal static SearchServiceApplication Restore(string name, SearchQueryAndSiteSettingsService service, SPIisWebServiceApplicationPool applicationPool, SearchTopologySettings topologySettings, SPPartitionOptions partitionOptions, bool keepId)
	{
		return Restore(name, service, applicationPool, topologySettings, partitionOptions, keepId, deferUpgradeActions: false);
	}

	internal static SearchServiceApplication Restore(string name, SearchQueryAndSiteSettingsService service, SPIisWebServiceApplicationPool applicationPool, SearchTopologySettings topologySettings, SPPartitionOptions partitionOptions, bool keepId, bool deferUpgradeActions)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747317u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Restoring search service application '{0}': keepId = {1}, deferUpgradeActions={2}.", name, keepId, deferUpgradeActions);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3457168u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreStarted, "new(full)", name, string.Empty);
		List<string> searchComponentsServerList = topologySettings.SearchComponentsServerList;
		List<SearchServiceInstance> serviceInstancesOnServers = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesOnServers<SearchServiceInstance>(searchComponentsServerList, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoSearchServiceInstanceOnServer));
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151873u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Provisioning search service instances for search service application '{0}'.", name);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(serviceInstancesOnServers);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CompleteSearchServiceInstanceProvisioning(serviceInstancesOnServers, delegate
		{
		});
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020886u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreProvisionedSearchOnServers, name, string.Empty);
		SearchServiceApplication searchServiceApplication = null;
		List<SearchDatabase> list = new List<SearchDatabase>();
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = null;
		try
		{
			SqlConnection.ClearAllPools();
			Microsoft.Office.Server.Search.Administration.Topology.SearchDatabaseTopologySettings searchDatabaseTopologySettings = new Microsoft.Office.Server.Search.Administration.Topology.SearchDatabaseTopologySettings();
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyXmlTransformer.ReadDatabasesFromXml(topologySettings.TopologyXmlDocument, searchDatabaseTopologySettings);
			DatabaseSettings adminSearchDatabaseSettings = searchDatabaseTopologySettings.AdminSearchDatabaseSettings;
			DatabaseSettings searchSettingsDatabaseSettings = searchDatabaseTopologySettings.SearchSettingsDatabaseSettings;
			if (adminSearchDatabaseSettings == null)
			{
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020887u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, name, keepId ? topologySettings.SearchServiceApplicationObjectId.ToString() : string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_AdminDBSettingsError_Text, CultureInfo.CurrentCulture));
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_AdminDBSettingsError_Text, CultureInfo.CurrentCulture));
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747318u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Attaching search admin database for search service application '{0}'.", name);
			SearchAdminDatabase searchAdminDatabase = SearchAdminDatabase.CreateInstance(service.Farm, adminSearchDatabaseSettings.ToDatabaseParameters(), SPDatabaseValidation.AttachExisting);
			if (keepId)
			{
				searchAdminDatabase.Id = adminSearchDatabaseSettings.DatabaseId;
			}
			searchAdminDatabase.Invalidate();
			searchAdminDatabase.Update();
			list.Add(searchAdminDatabase);
			SearchSettingsDatabase searchSettingsDatabase = null;
			if (searchSettingsDatabaseSettings != null && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5903711u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Attaching search settings database for search service application '{0}'.", name);
				searchSettingsDatabase = SearchSettingsDatabase.CreateInstance(service.Farm, searchSettingsDatabaseSettings.ToDatabaseParameters(), SPDatabaseValidation.AttachExisting);
				if (keepId)
				{
					searchSettingsDatabase.Id = searchSettingsDatabaseSettings.DatabaseId;
				}
				searchSettingsDatabase.Invalidate();
				searchSettingsDatabase.Update();
				list.Add(searchSettingsDatabase);
			}
			searchServiceApplication = new SearchServiceApplication(name, service, applicationPool, searchAdminDatabase, searchSettingsDatabase, partitionOptions);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747319u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search service application '{0}' created.", name);
			if (keepId)
			{
				searchServiceApplication.Id = topologySettings.SearchServiceApplicationObjectId;
				searchServiceApplication.applicationName = topologySettings.SearchServiceApplicationName;
				searchServiceApplication.Update();
			}
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020888u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCreatedSSA, searchServiceApplication.Name, searchServiceApplication.Id.ToString());
			searchServiceApplication.brStatus = BackupRestoreStatus.RestoreFixingTopology;
			searchServiceApplication.appState = 2;
			searchServiceApplication.SettingsSearchApi.UpdateConfigurationAfterRestore(searchServiceApplication.ApplicationName);
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU() || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMOSSSKUStandalone())
			{
				searchTopology = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)searchServiceApplication.SearchTopologyManager.CreateDefaultTopology(searchComponentsServerList.FirstOrDefault());
			}
			else
			{
				searchTopology = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)searchServiceApplication.CreateTopology();
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyXmlTransformer.ReadTopologyComponentsFromXml(topologySettings.TopologyXmlDocument, searchTopology);
			}
			try
			{
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ValidateHostControllerStatusOnSearchHosts(searchTopology.Components);
			}
			catch (InvalidOperationException ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2397787u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Hostcontroller status validation failed. Terminating the restore operation. \n {0}", ex);
				throw;
			}
			Microsoft.Office.Server.Search.Administration.Topology.Component component = (Microsoft.Office.Server.Search.Administration.Topology.Component)searchTopology.GetComponents().FirstOrDefault((ISearchComponent comp) => comp.GetType().Equals(typeof(Microsoft.Office.Server.Search.Administration.Topology.AdminComponent)));
			if (component == null)
			{
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020889u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, searchServiceApplication.Name, searchServiceApplication.Id.ToString(), Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_NoAdminComponentError_Text, CultureInfo.CurrentCulture));
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_NoAdminComponentError_Text, CultureInfo.CurrentCulture));
			}
			string serverName = component.ServerName;
			SPServer value = service.Farm.Servers.GetValue<SPServer>(serverName);
			SearchServiceInstance searchServiceInstance = ((value == null) ? null : value.ServiceInstances.GetValue<SearchServiceInstance>());
			if (searchServiceInstance == null)
			{
				throw new InvalidOperationException("There is no SearchServiceInstance in " + serverName + ". Failed to restore SearchServiceApplication.");
			}
			string defaultIndexLocation = searchServiceInstance.DefaultIndexLocation;
			searchServiceApplication.SettingsSearchApi.UpdateAdminComponentAfterRestore(serverName, defaultIndexLocation);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151874u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Updated admin component settings (Name : '{0}' , Server : '{1}') for search service application '{2}'.", component.Name, serverName, name);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151875u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Attaching search crawl store databases for search service application '{0}'.", name);
			foreach (DatabaseSettings crawlDatabaseSettings in searchDatabaseTopologySettings.CrawlDatabaseSettingsList)
			{
				SearchGathererDatabase searchGathererDatabase = SearchGathererDatabase.CreateInstance(service.Farm, crawlDatabaseSettings.ToDatabaseParameters(), SPDatabaseValidation.AttachExisting);
				if (keepId)
				{
					searchGathererDatabase.Id = crawlDatabaseSettings.DatabaseId;
				}
				searchGathererDatabase.Invalidate();
				searchGathererDatabase.Update();
				list.Add(searchGathererDatabase);
				searchServiceApplication.SettingsSearchApi.UpdateCrawlStoreId(crawlDatabaseSettings.DatabaseId, searchGathererDatabase.Id, searchGathererDatabase.Name);
			}
			List<ISearchComponent> list2 = (from comp in searchTopology.GetComponents()
				where comp.GetType() == typeof(Microsoft.Office.Server.Search.Administration.Topology.CrawlComponent)
				select comp).ToList();
			CrawlComponentCollection crawlComponentCollection = searchServiceApplication.CrawlComponents;
			if (EnumerableHelper.Count(list2) != EnumerableHelper.Count(crawlComponentCollection))
			{
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020890u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, searchServiceApplication.Name, searchServiceApplication.Id.ToString(), string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_Invalid_CrawlComponentCount_Error_Log), new object[3]
				{
					EnumerableHelper.Count(list2),
					EnumerableHelper.Count(crawlComponentCollection),
					name
				}));
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_Invalid_CrawlComponentCount_Error_Log), new object[3]
				{
					EnumerableHelper.Count(list2),
					EnumerableHelper.Count(crawlComponentCollection),
					name
				}));
			}
			int num = 0;
			foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)crawlComponentCollection)
			{
				searchServiceApplication.SettingsSearchApi.UpdateCrawlComponentAfterRestore(item.Id, list2[num++].ServerName, defaultIndexLocation);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151876u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Attaching search link store databases for search service application '{0}'.", name);
			foreach (DatabaseSettings linkDatabaseSettings in searchDatabaseTopologySettings.LinkDatabaseSettingsList)
			{
				SearchLinksDatabase searchLinksDatabase = SearchLinksDatabase.CreateInstance(service.Farm, linkDatabaseSettings.ToDatabaseParameters(), SPDatabaseValidation.AttachExisting);
				if (keepId)
				{
					searchLinksDatabase.Id = linkDatabaseSettings.DatabaseId;
				}
				searchLinksDatabase.Invalidate();
				searchLinksDatabase.Update();
				list.Add(searchLinksDatabase);
				searchServiceApplication.SettingsSearchApi.UpdateLinksStoreId(linkDatabaseSettings.DatabaseId, searchLinksDatabase.Id, searchLinksDatabase.Name);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151877u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Attaching analytics reporting store databases for search service application '{0}'.", name);
			foreach (DatabaseSettings analyticsReportingDatabaseSettings in searchDatabaseTopologySettings.AnalyticsReportingDatabaseSettingsList)
			{
				SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = SearchAnalyticsReportingDatabase.CreateInstance(service.Farm, analyticsReportingDatabaseSettings.ToDatabaseParameters(), SPDatabaseValidation.AttachExisting);
				if (keepId)
				{
					searchAnalyticsReportingDatabase.Id = analyticsReportingDatabaseSettings.DatabaseId;
				}
				searchAnalyticsReportingDatabase.Invalidate();
				searchAnalyticsReportingDatabase.Update();
				list.Add(searchAnalyticsReportingDatabase);
				searchServiceApplication.AnalyticsReportingDatabaseList.Add(searchAnalyticsReportingDatabase);
				searchServiceApplication.SettingsSearchApi.UpdateAnalyticsReportingStoreId(analyticsReportingDatabaseSettings.DatabaseId, searchAnalyticsReportingDatabase.Id, searchAnalyticsReportingDatabase.Name);
			}
			searchServiceApplication.brStatus = BackupRestoreStatus.RestoreUpgrading;
			searchServiceApplication.Update();
			searchServiceApplication.CreateLinkListForApplication();
			searchServiceApplication.AddServiceEndpoint("http", SPIisWebServiceBindingType.Http);
			searchServiceApplication.AddServiceEndpoint("https", SPIisWebServiceBindingType.Https, "");
			bool flag = true;
			foreach (SearchDatabase item2 in list)
			{
				if (item2.IsBackwardsCompatible != TriState.True)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3547409u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Database {0} is not backwards compatible", item2.FullName);
					flag = false;
				}
			}
			if (deferUpgradeActions && !flag)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3547410u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Error: Search Application cannot be restored without running upgrade actions");
				throw new InvalidOperationException("Cannot restore service application without running upgrade actions");
			}
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747320u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Restoring search service application '{0}' failed: {1}", name, ex2.ToString());
			string text = ((searchServiceApplication != null) ? searchServiceApplication.Id.ToString() : string.Empty);
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020891u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, name, text, ex2.ToString());
			if (searchServiceApplication != null)
			{
				try
				{
					searchServiceApplication.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			foreach (SearchDatabase item3 in list)
			{
				if (item3 != null)
				{
					try
					{
						item3.Delete();
					}
					catch (ArgumentException)
					{
					}
				}
			}
			throw;
		}
		searchServiceApplication.RunPostRestore(null, deferUpgradeActions);
		searchServiceApplication.ResetSystemManagerLocations();
		searchServiceApplication.InitPageImpressionPartitionInfo();
		searchServiceApplication.InitSearchAnalyticsPartitionInfo();
		searchServiceApplication.QueryLogSettings.Refresh();
		searchServiceApplication.SearchAnalyticsSettings.Refresh();
		try
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				searchServiceApplication.QueryGraph = topologySettings.QueryGraph;
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4031004u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "QueryGraph flag set to {0} for the Active Topology in Search service application '{1}'.", topologySettings.QueryGraph, name);
			}
			else
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(8230816u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "QueryGraph is not supported in on-premise configuration. Topology settings value : {0}", topologySettings.QueryGraph);
			}
		}
		catch (Exception ex5)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4031005u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Unable to set the QueryGraph flag, during Restore: {0}", ex5);
			throw;
		}
		searchServiceApplication.ActivateSearchTopologyInThirdPartyRestore(searchTopology);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151878u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Completed restoring search service application '{0}'.", name);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020892u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCompleted, searchServiceApplication.Name, searchServiceApplication.Id.ToString());
		return searchServiceApplication;
	}

	private void ActivateSearchTopologyInThirdPartyRestore(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151879u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Activating search topology '{0}' for search service application '{1}'.", searchTopology.TopologyId.ToString(), DisplayName);
		searchTopology.State = SearchTopologyState.Active;
		if (ActiveTopology is Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology2)
		{
			searchTopology2.State = SearchTopologyState.Inactive;
			SearchTopologyManager.Storage.StoreTopology(searchTopology2);
		}
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020893u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCreatedSearchTopology, searchTopology.TopologyId.ToString(), base.Name, base.Id.ToString());
		SearchTopologyManager.Storage.StoreTopology(searchTopology);
		searchTopology.Synchronize();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151880u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Activated search topology '{0}' for search service application '{1}'.", searchTopology.TopologyId.ToString(), DisplayName);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020894u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreActivatedSearchTopology, searchTopology.TopologyId.ToString(), base.Name, base.Id.ToString());
	}

	internal static SearchServiceApplication Restore(string name, SearchQueryAndSiteSettingsService service, SPIisWebServiceApplicationPool applicationPool, SPDatabaseParameters adminDBParameters, SearchServiceInstance adminComponentInstance)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747321u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Restoring (config-only) search service application '{0}'.", name);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020895u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreStarted, "new(config-only)", name, string.Empty);
		SearchServiceInstance[] instances = new SearchServiceInstance[1] { adminComponentInstance };
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(instances);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CompleteSearchServiceInstanceProvisioning(instances, delegate
		{
		});
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020896u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreProvisionedSearchOnServers, name, string.Empty);
		try
		{
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ValidateHostControllerStatusForConfigOnlyRestore(adminComponentInstance.Server.Name);
		}
		catch (InvalidOperationException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2397788u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Hostcontroller status validation failed. Terminating the restore operation.\n {0}", ex);
			throw;
		}
		SearchServiceApplication searchServiceApplication = null;
		SearchAdminDatabase searchAdminDatabase = null;
		SearchGathererDatabase searchGathererDatabase = null;
		SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = null;
		SearchLinksDatabase searchLinksDatabase = null;
		SearchSettingsDatabase searchSettingsDatabase = null;
		bool flag = false;
		try
		{
			SqlConnection.ClearAllPools();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747361u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Attaching search admin database for search service application '{0}'.", name);
			searchAdminDatabase = SearchAdminDatabase.CreateInstance(service.Farm, adminDBParameters, SPDatabaseValidation.AttachExisting);
			searchAdminDatabase.Invalidate();
			searchAdminDatabase.Update();
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7124243u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating the SearchSettings database for search service application '{0}'.", name);
				SPDatabaseParameters databaseParameters = SPDatabaseParameters.CreateParameters(name + "_SearchSettingsDB", adminDBParameters.Server, adminDBParameters.Username, adminDBParameters.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
				searchSettingsDatabase = SearchSettingsDatabase.CreateNew(SPFarm.Local, databaseParameters);
			}
			searchServiceApplication = new SearchServiceApplication(name, service, applicationPool, searchAdminDatabase, searchSettingsDatabase, SPPartitionOptions.UnPartitioned);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747362u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search service application '{0}' created.", name);
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020897u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCreatedSSA, searchServiceApplication.Name, searchServiceApplication.Id.ToString());
			searchServiceApplication.brStatus = BackupRestoreStatus.RestoreFixingTopology;
			searchServiceApplication.appState = 2;
			searchServiceApplication.configOnlyRestore = true;
			searchServiceApplication.SettingsSearchApi.UpdateConfigurationAfterRestore(searchServiceApplication.ApplicationName);
			adminComponentInstance = adminComponentInstance.Clone() as SearchServiceInstance;
			searchServiceApplication.SettingsSearchApi.UpdateAdminComponentAfterRestore(adminComponentInstance.Server.Name, adminComponentInstance.DefaultIndexLocation);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151881u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Updated admin component settings (Server : '{0}') for search service application '{1}'.", adminComponentInstance.Server.Name, name);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151882u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating the crawl store database for search service application '{0}'.", name);
			SPDatabaseParameters databaseParameters2 = SPDatabaseParameters.CreateParameters(name + "_CrawlDB", adminDBParameters.Server, adminDBParameters.Username, adminDBParameters.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
			searchGathererDatabase = SearchGathererDatabase.CreateNew(SPFarm.Local, databaseParameters2);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151883u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating the analytics reporting store database for search service application '{0}'.", name);
			SPDatabaseParameters databaseParameters3 = SPDatabaseParameters.CreateParameters(name + "_AnalyticsReportingDB", adminDBParameters.Server, adminDBParameters.Username, adminDBParameters.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
			searchAnalyticsReportingDatabase = SearchAnalyticsReportingDatabase.CreateNew(SPFarm.Local, databaseParameters3);
			searchServiceApplication.AnalyticsReportingDatabaseList.Add(searchAnalyticsReportingDatabase);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151884u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating the link store database for search service application '{0}'.", name);
			SPDatabaseParameters databaseParameters4 = SPDatabaseParameters.CreateParameters(name + "_LinksDB", adminDBParameters.Server, adminDBParameters.Username, adminDBParameters.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
			searchLinksDatabase = SearchLinksDatabase.CreateNew(SPFarm.Local, databaseParameters4);
			flag = searchAdminDatabase.IsMajorVersion15OrAbove();
			searchServiceApplication.SettingsSearchApi.UpdateAfterConfigRestore(searchGathererDatabase.Id, searchGathererDatabase.Name, searchAnalyticsReportingDatabase.Id, searchAnalyticsReportingDatabase.Name, searchLinksDatabase.Id, searchLinksDatabase.Name, flag, out var _);
			searchServiceApplication.brStatus = BackupRestoreStatus.RestoreUpgrading;
			searchServiceApplication.Update();
			searchServiceApplication.CreateLinkListForApplication();
			searchServiceApplication.AddServiceEndpoint("http", SPIisWebServiceBindingType.Http);
			searchServiceApplication.AddServiceEndpoint("https", SPIisWebServiceBindingType.Https, "");
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747363u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Restoring (config-only) search service application '{0}' failed: {1}", name, ex2.ToString());
			string text = ((searchServiceApplication != null) ? searchServiceApplication.Id.ToString() : string.Empty);
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020898u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, name, text, ex2.ToString());
			if (searchAdminDatabase != null)
			{
				try
				{
					searchAdminDatabase.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			if (searchGathererDatabase != null)
			{
				searchGathererDatabase.Unprovision();
				try
				{
					searchGathererDatabase.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			if (searchAnalyticsReportingDatabase != null)
			{
				searchAnalyticsReportingDatabase.Unprovision();
				try
				{
					searchAnalyticsReportingDatabase.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			if (searchLinksDatabase != null)
			{
				searchLinksDatabase.Unprovision();
				try
				{
					searchLinksDatabase.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			if (searchServiceApplication != null)
			{
				try
				{
					searchServiceApplication.Delete();
				}
				catch (ArgumentException)
				{
				}
			}
			throw;
		}
		searchServiceApplication.RunPostRestore(null);
		searchServiceApplication.ResetSystemManagerLocations();
		searchServiceApplication.ActivateDefaultSearchTopology(adminComponentInstance.Server.Name);
		if (!flag)
		{
			searchServiceApplication.LinksStores.Register(searchLinksDatabase);
			searchServiceApplication.AnalyticsReportingStores.Register(searchAnalyticsReportingDatabase);
		}
		searchServiceApplication.InitPageImpressionPartitionInfo();
		searchServiceApplication.InitSearchAnalyticsPartitionInfo();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151885u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Completed restoring (config-only) search service application '{0}'.", name);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020899u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCompleted, searchServiceApplication.Name, searchServiceApplication.Id.ToString());
		return searchServiceApplication;
	}

	public override void Update()
	{
		if (dirtyConfigProperties.Count > 0 || !SequentiallyCompareList(AutomaticallyCreatedStartAddresses, shadow_AutomaticallyCreatedStartAddresses) || !SequentiallyCompareList(QueryAccessList, shadow_QueryAccessList) || !SequentiallyCompareList(qp_PluggableSecurityTrimmerIds, shadow_qp_PluggableSecurityTrimmerIds) || !SequentiallyCompareList(qp_PluggableSecurityTrimmerTypeNames, shadow_qp_PluggableSecurityTrimmerTypeNames) || !SequentiallyCompareList(qp_PluggableSecurityTrimmerProperties, shadow_qp_PluggableSecurityTrimmerProperties) || !SequentiallyCompareList(qp_PluggableSecurityTrimmerIsPrePhase, shadow_qp_PluggableSecurityTrimmerIsPrePhase))
		{
			NeedsStoreInAdminDB = true;
		}
		base.Update();
		if (NeedsStoreInAdminDB && base.Status == SPObjectStatus.Online)
		{
			StoreConfigurationSettingsInAdminDB(checkPerPropertyFlag: true);
		}
	}

	internal SearchActivity SetSearchActivity(string id, string type, DateTime startTime, DateTime expireTime, string description, bool maintenace, bool scheduled)
	{
		SearchActivity searchActivity = null;
		List<Exception> list = new List<Exception>();
		IEnumerable<ISearchComponent> enumerable = from c in ActiveTopology.GetComponents()
			where c is Microsoft.Office.Server.Search.Administration.Topology.AdminComponent
			select c;
		foreach (ISearchComponent item in enumerable)
		{
			try
			{
				IAdminServiceManagementAgent managementAgentClient = SearchTopologyManager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(item.Name, "AdminService");
				searchActivity = managementAgentClient.SetSearchActivity(id, type, startTime, expireTime, description, maintenace, scheduled);
			}
			catch (Exception ex)
			{
				list.Add(ex);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7624664u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Search Application {0}: Failed to communicate with FSA {1}. {2}", base.Name, item.Name, ex);
			}
		}
		if (searchActivity == null && list.Count > 0)
		{
			throw new AggregateException(list);
		}
		return searchActivity;
	}

	internal void ClearSearchActivity(string id)
	{
		List<Exception> list = new List<Exception>();
		bool flag = false;
		IEnumerable<ISearchComponent> enumerable = from c in ActiveTopology.GetComponents()
			where c is Microsoft.Office.Server.Search.Administration.Topology.AdminComponent
			select c;
		foreach (ISearchComponent item in enumerable)
		{
			try
			{
				IAdminServiceManagementAgent managementAgentClient = SearchTopologyManager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(item.Name, "AdminService");
				managementAgentClient.ClearSearchActivity(id);
				flag = true;
			}
			catch (Exception ex)
			{
				list.Add(ex);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7624665u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Search Application {0}: Failed to communicate with FSA {1}. {2}", base.Name, item.Name, ex);
			}
		}
		if (!flag)
		{
			throw new AggregateException(list);
		}
	}

	internal IEnumerable<SearchActivity> GetSearchActivity(string id, string type, bool includeFinished, bool onlyMaintenance, bool onlyScheduled)
	{
		IAdminServiceManagementAgent managementAgentClient = SearchTopologyManager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(SearchTopologyManager.SystemManager.NodeName, "AdminService");
		return managementAgentClient.GetSearchActivity(id, type, includeFinished, onlyMaintenance, onlyScheduled);
	}

	internal void EnsureAdminWriteAccess()
	{
		DemandAdministrationAccess(SPCentralAdministrationRights.Write);
	}

	internal void SetQscPropertiesNeedUpdate()
	{
		dirtyConfigProperties.Add(BackupRestoreProperties.QscProperties);
	}

	internal void SetLingComponentsStatusPropertiesNeedUpdate()
	{
		dirtyConfigProperties.Add(BackupRestoreProperties.LingComponentsStatusProperties);
	}

	internal void SetRecommendationsPropertiesNeedUpdate()
	{
		dirtyConfigProperties.Add(BackupRestoreProperties.RecommendationsProperties);
	}

	private void InitInternalSettingsPlacedInAdminDb()
	{
		ImsQueryInternalUri = new Microsoft.Office.Server.Search.Administration.StringSearchSetting(this, Microsoft.Office.Server.Search.Administration.SearchSetting.SearchSettingDatabaseType.Config, "ImsQueryInternalUri", "");
	}

	public IList<Uri> GetSystemManagerLocationFromDb(Lease currentLease)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2220378u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Getting systemmanagerlocation from db");
		Lease lease = LookupSearchAdminLeaseDb();
		lock (systemManagerLocationsLock)
		{
			if (lease == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2220379u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Unable to get systemmanagerlocation from db");
				return systemManagerLocations;
			}
			if (currentLease != null && currentLease.MemberName.Equals(lease.MemberName) && currentLease.TimeStamp.Equals(lease.TimeStamp))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2220380u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Lease not changed in db " + systemManagerLocations.First());
				return systemManagerLocations;
			}
			string uriString = lease.MemberName.Replace("Services/InvokerService", "Management");
			systemManagerLocations = new List<Uri>
			{
				new Uri(uriString)
			};
			systemManagerLease = lease;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2220381u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Got new systemmanagerlocation from db " + systemManagerLocations.First());
			return systemManagerLocations;
		}
	}

	private Lease LookupSearchAdminLeaseDb()
	{
		using (SqlCommand sqlCommand = new SqlCommand("proc_MSS_GetLease"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add(new SqlParameter("@ParamClusterName", "SystemManager"));
			try
			{
				using SqlDataReader sqlDataReader = SearchAdminDatabase.SqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader != null && sqlDataReader.Read())
				{
					string text = sqlDataReader["MemberName"].ToString();
					return new Lease(text.Trim(), 0, 0L, int.Parse(sqlDataReader["Sequence"].ToString()), long.Parse(sqlDataReader["TimeStamp"].ToString()), isReadOnly: false, -1L);
				}
			}
			catch (SqlException ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2220382u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Failed to get lease: {0}", ex);
			}
		}
		return null;
	}

	internal void ResetSystemManagerLocations()
	{
		lock (systemManagerLocationsLock)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2360780u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Resetting system manager locations");
			SqlCommand sqlCommand = new SqlCommand("TRUNCATE TABLE dbo.MSSSearchLease");
			sqlCommand.CommandType = CommandType.Text;
			SqlCommand command = sqlCommand;
			try
			{
				SearchAdminDatabase.SqlSession.ExecuteReader(command);
			}
			catch (SqlException ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2360781u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Unable to clean lease table: {0}", ex);
				throw;
			}
			systemManagerLocations = null;
			systemManagerLease = null;
		}
	}

	public ISearchTopology GetTopology(Guid topologyid)
	{
		return SearchTopologyManager.GetTopology(topologyid);
	}

	public ISearchTopology CreateTopology()
	{
		return SearchTopologyManager.Create();
	}

	public ISearchTopology CreateTopology(ISearchTopology existingTopology)
	{
		return SearchTopologyManager.Create(existingTopology);
	}

	private void UpdateConfiguration(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625097u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Updating configurations.");
		TimeSpan timeSpan = TimeSpan.FromMinutes(10.0);
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		try
		{
			IAdminServiceManagementAgent managementAgentClient = manager.SystemManager.GetManagementAgentClient<IAdminServiceManagementAgent>(manager.SystemManager.NodeName, "AdminService");
			while (managementAgentClient.IsPendingReconfiguration)
			{
				if ((double)stopwatch.ElapsedMilliseconds > timeSpan.TotalMilliseconds)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625098u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Polling for BasicAdmin busy has timed out.");
					throw new CommunicationException("Timed out waiting for IsPendingReconfiguration to become false");
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625099u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "BasicAdmin is busy. IsPendingReconfiguration returned true. Will re-try again.");
				Thread.Sleep(TimeSpan.FromSeconds(20.0));
			}
			AsyncHandle handle = managementAgentClient.StartUpdateConfiguration();
			bool status;
			while (!managementAgentClient.PollUpdateConfiguration(handle, out status))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625100u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Waiting for system manager to start applying constellation.");
				Thread.Sleep(TimeSpan.FromSeconds(20.0));
			}
			while (managementAgentClient.IsPendingReconfiguration)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625101u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Waiting until pending configurations to finish.");
				Thread.Sleep(TimeSpan.FromSeconds(10.0));
			}
		}
		catch (CommunicationException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625102u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Failed to Update configuration. {0}", ex);
			throw ex.PreserveStackTrace();
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625103u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Configurations updated.");
	}

	public bool ForceJunoConfigUpdate()
	{
		List<string> list = new List<string>();
		list.Add("ContentTransformation/ContentEngine");
		list.Add("InteractionEngine");
		list.Add("AnalysisEngine");
		list.Add("IndexController");
		List<string> list2 = list;
		TimeSpan retryTimeout = TimeSpan.FromMinutes(15.0);
		TimeSpan timeSpan = TimeSpan.FromMinutes(5.0);
		foreach (string item in list2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625104u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Pushing configuration for management agent {0}", item);
			try
			{
				int handle = RetryNodeOperationWhileNoEndPoint((INodeOperationsManagementAgent agent) => agent.PushConfiguration(), item, retryTimeout, 15000, 180000);
				DateTime dateTime = DateTime.UtcNow.Add(timeSpan);
				while (!RetryNodeOperationWhileNoEndPoint((INodeOperationsManagementAgent agent) => agent.NodeOperationFinished(handle), item, timeSpan, 15000, 15000) && DateTime.UtcNow < dateTime)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625105u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Configuration push not finished yet. Sleeping {0} ms before retry.", 15000);
					Thread.Sleep(15000);
				}
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625106u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Failed to push config for management agent {0}: {1}", item, ex);
				return false;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625107u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Pushed config for management agent {0}", item);
		}
		try
		{
			UpdateConfiguration(SearchTopologyManager);
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625108u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Failed to update configuration, {0}", ex2);
			return false;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625109u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Forced config updated completed.");
		return true;
	}

	private T RetryNodeOperationWhileNoEndPoint<T>(Func<INodeOperationsManagementAgent, T> func, string agentName, TimeSpan retryTimeout, int constSleepTimeMs, int constMaxSleepTimeMs, int operationTimeoutMs = 60000)
	{
		Exception ex = null;
		DateTime utcNow = DateTime.UtcNow;
		SystemClient systemClient = null;
		int num = 1;
		while (DateTime.UtcNow - utcNow < retryTimeout)
		{
			try
			{
				systemClient = GetSystemClient();
				INodeOperationsManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<INodeOperationsManagementAgent>(systemClient.NodeName, agentName);
				((IContextChannel)managementAgentClient).OperationTimeout = TimeSpan.FromMilliseconds(operationTimeoutMs);
				return func(managementAgentClient);
			}
			catch (ControllerException ex2)
			{
				ex = ex2;
			}
			catch (EndpointNotFoundException ex3)
			{
				ex = ex3;
			}
			catch (ServerTooBusyException ex4)
			{
				ex = ex4;
			}
			catch (InvalidOperationException ex5)
			{
				ex = ex5;
			}
			catch (TimeoutException ex6)
			{
				ex = ex6;
			}
			catch (FaultException exception)
			{
				throw exception.PreserveStackTrace();
			}
			catch (CommunicationException ex7)
			{
				ex = ex7;
			}
			finally
			{
				systemClient?.Disconnect();
			}
			int val = num * constSleepTimeMs;
			val = Math.Min(val, constMaxSleepTimeMs);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151942u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Connection problems with the management agent '{0}'. Sleeping {1} ms before next retry.", agentName, val);
			if (Microsoft.Office.Server.Diagnostics.ULS.ShouldTrace(Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151943u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Exception from WCF connection/call: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
			}
			Thread.Sleep(val);
			num++;
		}
		throw ex.PreserveStackTrace();
	}

	internal SystemClient GetSystemClient(IList<Uri> systemManagerLocations = null)
	{
		if (systemManagerLocations == null)
		{
			systemManagerLocations = SystemManagerLocations;
		}
		if (systemManagerLocations == null || systemManagerLocations.Count == 0)
		{
			throw new InvalidOperationException("No system manager locations set, search application might not be ready yet.");
		}
		SearchRuntimeService service = SearchRuntimeService.GetService(base.Farm);
		EndpointIdentity endpointIdentity = ((service != null && service.ProcessIdentity != null && service.ProcessIdentity.Username != null) ? EndpointIdentity.CreateUpnIdentity(service.ProcessIdentity.Username) : null);
		if (endpointIdentity == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1705360u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Endpoint identity could not be created and is null");
		}
		Binding binding = ClientFactory.CreateBinding(systemManagerLocations[0], bufferedMode: true, secureConnections: true);
		SharePointServiceConfigurator serviceConfigurator = new SharePointServiceConfigurator();
		SystemClient systemClient = new SystemClient(binding, endpointIdentity, serviceConfigurator);
		systemClient.SystemManagerLocations = systemManagerLocations;
		SystemClient systemClient2 = systemClient;
		if (!systemClient2.Connect())
		{
			throw new InvalidOperationException("Failed to connect to system manager. SystemManagerLocations: " + string.Join(", ", systemManagerLocations), systemClient2.ConnectionException);
		}
		return systemClient2;
	}

	public bool ForceNodeRunnerLargeObjectHeapCompaction(string nodeName)
	{
		return InvokeNodeControllerManagementAgent(nodeName, (INodeControllerManagementAgent agent) => agent.CompactLargeObjectHeap());
	}

	public bool ForceNodeRunnerGarbageCollection(string nodeName)
	{
		return InvokeNodeControllerManagementAgent(nodeName, (INodeControllerManagementAgent agent) => agent.ForceGarbageCollection());
	}

	internal bool InvokeNodeControllerManagementAgent(string nodeName, Func<INodeControllerManagementAgent, bool> operation)
	{
		Exception exception = null;
		_ = DateTime.UtcNow;
		for (int i = 1; i <= 3; i++)
		{
			SystemClient systemClient = null;
			try
			{
				systemClient = GetSystemClient();
				INodeControllerManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<INodeControllerManagementAgent>(nodeName, "NodeController");
				return operation(managementAgentClient);
			}
			catch (EndpointNotFoundException ex)
			{
				exception = ex;
			}
			catch (ServerTooBusyException ex2)
			{
				exception = ex2;
			}
			catch (InvalidOperationException ex3)
			{
				exception = ex3;
			}
			catch (TimeoutException ex4)
			{
				exception = ex4;
			}
			catch (FaultException exception2)
			{
				throw exception2.PreserveStackTrace();
			}
			catch (CommunicationException ex5)
			{
				exception = ex5;
			}
			finally
			{
				systemClient?.Disconnect();
			}
			Thread.Sleep(TimeSpan.FromSeconds(i));
		}
		throw exception.PreserveStackTrace();
	}

	internal void ValidateNewState(Microsoft.Office.Server.Search.Administration.SearchApplicationState newState)
	{
		bool flag = appState == 0;
		if (newState == Microsoft.Office.Server.Search.Administration.SearchApplicationState.MovePartitions && appState == 32)
		{
			flag = true;
		}
		if (!flag)
		{
			string text = BuildStateString(appState);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_InvalidApplicationState), new object[2]
			{
				newState.ToString(),
				text
			}));
		}
	}

	internal void SetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState state)
	{
		SetBackupRestoreStates(BackupRestoreStatus.None, state, ignoreBackupRestoreStatusFlag: true, ignoreSearchApplicationStateFlag: false);
	}

	internal void ResetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState state)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1848714u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "ResetApplicationState: Application '{0}', resetting state {1} ({2}), current state {3}", ToString(), (int)state, state.ToString(), appState);
		SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
		searchServiceApplication.appState &= (int)(~state);
		searchServiceApplication.Update();
	}

	internal static string BuildStateString(int state)
	{
		string text = string.Empty;
		string format = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_ApplicationStateFormatString);
		foreach (Microsoft.Office.Server.Search.Administration.SearchApplicationState value in Enum.GetValues(typeof(Microsoft.Office.Server.Search.Administration.SearchApplicationState)))
		{
			if (((uint)state & (uint)value) != 0)
			{
				text = ((!string.IsNullOrEmpty(text)) ? string.Format(format, text, value.ToString()) : value.ToString());
			}
		}
		return text;
	}

	public void RefreshComponents()
	{
		AdminComponent.Initialized = false;
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)CrawlComponents)
		{
			item.SetState(CrawlComponentState.Uninitialized);
		}
	}

	protected override void ProvisionInstances()
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServerFarm)
		{
			base.ProvisionInstances();
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(16807893u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Common, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Scheduling SSA (name '{0}' and type '{1}') provisioning instances jobs.", DisplayName, GetType().FullName);
		List<ServiceApplicationInstanceProvisioningJobDefinition> list = new List<ServiceApplicationInstanceProvisioningJobDefinition>(ServiceInstances.Count);
		foreach (SPServiceInstance item in ServiceInstances.Where((SPServiceInstance serviceInstance) => serviceInstance.Status == SPObjectStatus.Online))
		{
			ServiceApplicationInstanceProvisioningJobDefinition serviceApplicationInstanceProvisioningJobDefinition = new ServiceApplicationInstanceProvisioningJobDefinition(this, item.Server, item.Id);
			list.Add(serviceApplicationInstanceProvisioningJobDefinition);
			serviceApplicationInstanceProvisioningJobDefinition.RunNow();
		}
		list.WaitForAllSharepointJobs(base.Id.ToString(), TimeSpan.FromMinutes(60.0));
	}

	private SPIisWebServiceEndpoint GetEndpointByName(string endpointName)
	{
		if (endpointName == null)
		{
			return null;
		}
		SPIisWebServiceEndpoint result = null;
		foreach (SPIisWebServiceEndpoint endpoint in Endpoints)
		{
			if (string.Equals(endpointName, endpoint.Name, StringComparison.Ordinal))
			{
				result = endpoint;
				break;
			}
		}
		return result;
	}

	private bool UpgradeEndpoints()
	{
		bool result = false;
		SPIisWebServiceEndpoint endpointByName = GetEndpointByName(string.Empty);
		if (null != endpointByName)
		{
			try
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731342455u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Removing the net.tcp endpoint from application '{0}", ToString());
				SPIisWebServiceEndpoint defaultEndpoint = DefaultEndpoint;
				if (null != defaultEndpoint && string.Equals(endpointByName.Name, defaultEndpoint.Name, StringComparison.Ordinal))
				{
					SPIisWebServiceEndpoint endpointByName2 = GetEndpointByName("http");
					SPIisWebServiceEndpoint endpointByName3 = GetEndpointByName("https");
					if (null != endpointByName2)
					{
						DefaultEndpoint = endpointByName2;
						Update();
					}
					else
					{
						if (!(null != endpointByName3))
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731342456u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "An error occurred while deleting the net.tcp endpoint from application '{0}'.  The net.tcp endpoint cannot be deleted because an alternative default endpoint cannot be found.", ToString());
							return result;
						}
						DefaultEndpoint = endpointByName3;
						Update();
					}
				}
				endpointByName.Unprovision();
				endpointByName.Delete();
				Update();
				result = true;
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731342457u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "An error occurred while deleting the net.tcp endpoint from application '{0}'.  Exception details: {1}", ToString(), ex.ToString());
			}
		}
		return result;
	}

	public override void Provision()
	{
		if (base.Status == SPObjectStatus.Online)
		{
			if (UpgradeEndpoints())
			{
				base.Provision();
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747380u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search service application  '{0}' is Online.", base.Name);
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747381u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Provisioning search service application '{0}'.", base.Name);
		if (base.Service.Status != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020928u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_ProvisionFailed, base.Id.ToString(), base.Name, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_ServiceIsOffline));
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_ServiceIsOffline));
		}
		SynchronizeDatabases();
		try
		{
			Microsoft.Office.Server.Search.Administration.LocationFactory.CreateOOBLocations(this);
			ResultItemTypeDatabase.ProvisionOOBResultTypes();
			bool enabled = SPServiceApplicationUtilities.GetPartitionOptions(this) != SPPartitionOptions.UnPartitioned;
			UpdatePartitionIdManagedProperty(enabled);
		}
		catch (SearchObjectReadOnlyDatabaseException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6697935u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Warning: Search Application {0}: Failed to update read-only SQL database: {1}", base.Name, ex.Message);
		}
		catch (SqlException sqlException)
		{
			ProcessSqlExceptionDuringRestore(sqlException);
		}
		catch (DatabaseException dbException)
		{
			ProcessDatabaseExceptionDuringRestore(dbException);
		}
		GenerateTripleDESKey();
		GenerateAESEncryptionKey();
		Microsoft.Office.Server.Search.Administration.CrawlReportCleanupJobDefinition.EnsureJob(this);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2168325u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Custom Dictionary Deployment timer job will not provisioned for this SKU. Installed Product Id: {0}", SetupLicensing.DominantInstalledProduct);
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition.EnsureJob(this);
		}
		Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition.EnsureJob(this);
		Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition.EnsureJob(this);
		Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition.EnsureJob(this);
		Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition.EnsureJob(this);
		AnalyticsJobDefinition.RegisterJob(this);
		UsageAnalyticsJobDefinition.RegisterJob(this);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition.EnsureJob(this);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2228829u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Query Classification Dictionary Update timer job will not provisioned for this SKU. Installed Product Id: {0}", SetupLicensing.DominantInstalledProduct);
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition.EnsureJob(this);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747382u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Provisioning TraceDiagnosticsProvider.");
		TraceDiagnosticsProvider.ProvisionJob(SearchService);
		UpgradeEndpoints();
		AnalyticsServiceAdministrationImpl.Provision();
		base.Provision();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151886u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search service application '{0}' is Online.", base.Name);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446034u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Initializing the Child Object [ SearchTopologyActivationInfo ] of the Search Service Application.");
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(this).Clear();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2470733u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Initializing the Child Object [ SearchTopologyActivationExceptionData ] of the Search Service Application.");
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData.GetInstance(this).Clear();
		if (brStatus == BackupRestoreStatus.RestorePostUpgrade)
		{
			CompleteRestore();
		}
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020929u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_ProvisionCompleted, base.Id.ToString(), base.Name);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747568u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Provisioned search service application '{0}'.", base.Name);
	}

	private void DeleteAnalyticsFiles()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2159499u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Starting deletion of analytics data");
		string text = null;
		for (int num = 0; num < 3; num++)
		{
			try
			{
				using (SystemClient systemClient = GetSystemClient())
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4036034u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "[DeleteAnalyticsFiles] - SSA - SystemManagerLocation - {0}", SystemManagerLocations.First().ToString());
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4036035u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "[DeleteAnalyticsFiles] - Getting System Client Info : NodeName - {0}, SystemName - {1}, SystemManagerLocation - {2}", systemClient.NodeName, systemClient.SystemName, systemClient.SystemManagerLocations.First().ToString());
					IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
					((IContextChannel)managementAgentClient).OperationTimeout = TimeSpan.FromMinutes(5.0);
					managementAgentClient.DeleteData();
				}
				text = null;
			}
			catch (Exception ex)
			{
				text = ex.Message;
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2159500u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Deletion attempt {0} of {1} for analytics data failed: {2}", num + 1, 3, ex);
				goto IL_012c;
			}
			break;
			IL_012c:
			if (num + 1 < 3)
			{
				Thread.Sleep(TimeSpan.FromSeconds(60.0));
			}
		}
		if (text == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2159501u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Deletion of analytics data completed");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2159502u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Skipped deletion of analytics data: {0}", text);
	}

	public override void Unprovision(bool deleteData)
	{
		AnalyticsJobDefinition.UnregisterJob(this);
		UsageAnalyticsJobDefinition.UnregisterJob(this);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition job = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition.GetJob(this);
		if (job != null)
		{
			job.Delete();
		}
		Microsoft.Office.Server.Search.Administration.CrawlReportCleanupJobDefinition job2 = Microsoft.Office.Server.Search.Administration.CrawlReportCleanupJobDefinition.GetJob(this);
		if (job2 != null)
		{
			job2.Delete();
		}
		Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition job3 = Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition.GetJob(this);
		if (job3 != null)
		{
			job3.Delete();
		}
		Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition job4 = Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition.GetJob(this);
		if (job4 != null)
		{
			job4.Delete();
		}
		Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition job5 = Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition.GetJob(this);
		if (job5 != null)
		{
			job5.Delete();
		}
		Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition job6 = Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition.GetJob(this);
		if (job6 != null)
		{
			job6.Delete();
		}
		Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition job7 = Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition.GetJob(this);
		if (job7 != null)
		{
			job7.Delete();
		}
		Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition job8 = Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition.GetJob(this);
		if (job8 != null)
		{
			job8.Delete();
		}
		if (SearchAdminDatabase != null && deleteData)
		{
			DeleteAnalyticsFiles();
		}
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition activationJob = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager.GetActivationJob(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition.GetJobName(this));
		if (activationJob != null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446031u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology activation is in progress. Forcefully killing the search topology activation timer job");
			activationJob.DeleteJob();
		}
		if (SearchAdminDatabase != null && ActiveTopology is Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446032u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Setting the active topology to Inactive, so that Sync will not run anymore");
			searchTopology.State = SearchTopologyState.Inactive;
			SearchTopologyManager.Storage.StoreTopology(searchTopology);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446033u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Trying to remove all search components in {0}", DisplayName);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.DeleteAllActiveNodes(this);
		if (SearchAdminDatabase != null)
		{
			DeleteCrawlComponents();
			foreach (CrawlStore item in (IEnumerable<CrawlStore>)CrawlStores)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747573u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleting Crawl Store '{0}'.", item.Name);
				item.Delete(deleteData);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747574u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Crawl Store '{0}' has been deleted.", item.Name);
			}
			foreach (AnalyticsReportingStore item2 in (IEnumerable<AnalyticsReportingStore>)AnalyticsReportingStores)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1835693623u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleting Analytics Reporting Store '{0}'.", item2.Name);
				item2.Delete(deleteData);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1835693624u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Analytics Reporting Store '{0}' has been deleted.", item2.Name);
			}
			foreach (LinksStore item3 in (IEnumerable<LinksStore>)LinksStores)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1835693625u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleting Links Store '{0}'.", item3.Name);
				item3.Delete(deleteData, validateEmpty: false);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1835693872u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Links Store '{0}' has been deleted.", item3.Name);
			}
			string name = SearchAdminDatabase.Name;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747575u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Deleting SearchAdminDatabase '{0}'.", name);
			if (deleteData)
			{
				SearchAdminDatabase.Unprovision();
			}
			SearchAdminDatabase.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747576u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchAdminDatabase '{0}' has been deleted.", name);
		}
		if (SearchSettingsDatabase != null)
		{
			string name2 = SearchSettingsDatabase.Name;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5903712u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Deleting SearchSettingsDatabase '{0}'.", name2);
			if (deleteData)
			{
				SearchSettingsDatabase.Unprovision();
			}
			SearchSettingsDatabase.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5903713u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchSettingsDatabase '{0}' has been deleted.", name2);
		}
		try
		{
			CrawlAccountMasterKey = null;
		}
		catch (SPUpdatedConcurrencyException)
		{
			SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
			int num = 3;
			for (int i = 0; i < num; i++)
			{
				try
				{
					searchServiceApplication.CrawlAccountMasterKey = null;
					break;
				}
				catch (SPUpdatedConcurrencyException)
				{
					searchServiceApplication = searchServiceApplication.Clone() as SearchServiceApplication;
				}
			}
		}
		base.Unprovision(deleteData);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020930u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_UnprovisionCompleted, base.Id.ToString(), base.Name);
	}

	private void DeleteCrawlComponents()
	{
		if (base.Status != SPObjectStatus.Online || ActiveRestoreIsRunning || !AdminComponent.Initialized)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2230421u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Skipping DeleteCrawlComponents for search application : '{0}' because SSA or admin component is not online or an active restore operation is running .", base.Name);
			return;
		}
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)CrawlComponents)
		{
			item.SetDesiredState(CrawlComponentState.Uninitialized);
		}
		DateTime dateTime = DateTime.UtcNow.AddMinutes(5.0);
		bool flag = false;
		while (DateTime.UtcNow < dateTime)
		{
			flag = CrawlComponents.All((CrawlComponent comp) => comp.State == CrawlComponentState.Uninitialized);
			if (flag)
			{
				break;
			}
			Thread.Sleep(2000);
		}
		if (!flag)
		{
			foreach (CrawlComponent item2 in (IEnumerable<CrawlComponent>)CrawlComponents)
			{
				if (item2.State != CrawlComponentState.Uninitialized)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2396230u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "DeleteCrawlComponents: Ignoring failure to delete crawl component {0}, status is {1} after 5 minutes, ServerId: {2}.", item2.Name, item2.State, item2.ServerId);
				}
			}
		}
		SettingsSearchApi.UpdateAdminComponent(null, Guid.Empty, null, null);
		if (!SettingsSearchApi.WaitForAdminComponentChange(Guid.Empty, string.Empty, TimeSpan.FromMinutes(5.0)))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2396231u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "DeleteCrawlComponents: Ignoring failure to delete admin component {0} on server {1}", AdminComponent.Name, AdminComponent.ServerId);
		}
	}

	public override void Delete()
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService.DeleteApplication(this);
		Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext.DeleteInstance(base.Id);
		base.Delete();
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020931u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_Deleted, base.Id.ToString(), base.Name);
	}

	private void GenerateTripleDESKey()
	{
		if (tripleDESKey != null)
		{
			return;
		}
		try
		{
			TripleDESCryptoServiceProvider tripleDESCryptoServiceProvider = new TripleDESCryptoServiceProvider();
			tripleDESCryptoServiceProvider.KeySize = 192;
			tripleDESCryptoServiceProvider.GenerateKey();
			tripleDESKey = tripleDESCryptoServiceProvider.Key;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747577u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to generate ramdom encryption key. Exception: {0}", ex);
			throw;
		}
	}

	private byte[] GetAESEncryptionKeyByteArray(SPEncryptedString secureKey)
	{
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			SecureString secureStringValue = secureKey.SecureStringValue;
			string text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringToString(secureStringValue);
			return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StringToBytes(text);
		}
	}

	private void GenerateAESEncryptionKey()
	{
		if (aesEncryptionKey != null)
		{
			return;
		}
		try
		{
			using AesCryptoServiceProvider aesCryptoServiceProvider = new AesCryptoServiceProvider();
			aesCryptoServiceProvider.KeySize = 128;
			aesCryptoServiceProvider.GenerateKey();
			aesEncryptionKey = new SPEncryptedString(null, this);
			aesEncryptionKey.UpdateSecureStringValue(SPSecureString.FromString(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.BytesToString(aesCryptoServiceProvider.Key)));
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1339913u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to generate random encryption key. Exception: {0}", ex);
			throw;
		}
	}

	internal void ProvisionLocal(SearchQueryAndSiteSettingsServiceInstance serviceInstance)
	{
		ProvisionLocal((SPServiceInstance)serviceInstance);
	}

	internal void UnprovisionLocal(SearchQueryAndSiteSettingsServiceInstance serviceInstance)
	{
		UnprovisionLocal((SPServiceInstance)serviceInstance);
	}

	public override void SetAdministrationAccessControl(SPCentralAdministrationSecurity security)
	{
		base.SetAdministrationAccessControl(security);
		SynchronizeDatabases();
	}

	public new bool CheckAdministrationAccess(SPCentralAdministrationRights rights)
	{
		return base.CheckAdministrationAccess(rights);
	}

	protected override void OnProcessIdentityChanged(SecurityIdentifier processSecurityIdentifier)
	{
		base.OnProcessIdentityChanged(processSecurityIdentifier);
		SynchronizeDatabases();
	}

	private void SetBackupRestoreStatus(BackupRestoreStatus br)
	{
		SetBackupRestoreStates(br, Microsoft.Office.Server.Search.Administration.SearchApplicationState.Backup, ignoreBackupRestoreStatusFlag: false, ignoreSearchApplicationStateFlag: true);
	}

	private void SetBackupRestoreStates(BackupRestoreStatus backupRestoreStatus, Microsoft.Office.Server.Search.Administration.SearchApplicationState searchApplicationState, bool ignoreBackupRestoreStatusFlag, bool ignoreSearchApplicationStateFlag)
	{
		if (!ignoreBackupRestoreStatusFlag)
		{
			brStatus = backupRestoreStatus;
		}
		if (!ignoreSearchApplicationStateFlag)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199695u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SetApplicationState: Application '{0}', setting state {1} ({2}), current state {3}", ToString(), (int)searchApplicationState, searchApplicationState.ToString(), appState);
			ValidateNewState(searchApplicationState);
			appState |= (int)searchApplicationState;
		}
		Update();
	}

	internal bool OnPrepareBackup(SPBackupInformation args)
	{
		args.SetParameter("Id", base.Id);
		if (args.Self.CanBackup)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747617u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Entering OnPrepareBackup for search service application '{0}' ('{1}')", base.Name, DisplayName);
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020932u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupStarted, args.BackupMethod.ToString().ToLower(), base.Name, base.Id.ToString());
			try
			{
				ValidateNewState(Microsoft.Office.Server.Search.Administration.SearchApplicationState.Backup);
			}
			catch (InvalidOperationException ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151887u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup failed for search service application '{0}'. A search service application in state '{1}' can't start a backup. {2}", base.Name, BuildStateString(appState), ex.ToString());
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020933u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), ex.ToString());
				throw;
			}
			if (SearchTopologyManager.IsTopologyActivationInProgress || ActiveTopology.State != SearchTopologyState.Active)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151888u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup failed for search service application '{0}'. A topology change is in progress.", base.Name);
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020934u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_TopologyChangeInProgress, CultureInfo.CurrentCulture));
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_TopologyChangeInProgress, CultureInfo.CurrentCulture));
			}
			try
			{
				StoreConfigurationSettingsInAdminDB(checkPerPropertyFlag: false);
			}
			catch (SqlException ex2)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731343664u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Backup failed for search service application '{0}'. Writing backup & restore properties to admin database failed due to exception: {1}.", base.Name, ex2.ToString());
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020935u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), ex2.ToString());
				throw;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747618u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "OnPrepareBackup completed for search service application '{0}'.", base.Name);
		}
		return true;
	}

	internal bool OnBackup(SPBackupInformation args)
	{
		args.CurrentProgress = 0;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747619u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Entering OnBackup for search service application '{0}' ('{1}')", base.Name, DisplayName);
		if (HasFailures(args))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747620u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup failed for search service application '{0}' since there are failures in one or more items of the backup tree.", base.Name);
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020936u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), args.FailureMessage);
			return false;
		}
		Microsoft.Office.Server.Search.Administration.SearchBackupStatusMonitor searchBackupStatusMonitor = Microsoft.Office.Server.Search.Administration.SearchBackupStatusMonitor.Create(this);
		try
		{
			try
			{
				searchBackupStatusMonitor.StartBackup();
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception ex3)
			{
				args.FailureMessage = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_FailedToStartBackup_Error), new object[2] { DisplayName, ex3.StackTrace });
				return false;
			}
			bool flag = true;
			bool flag2 = true;
			try
			{
				UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Update : Updates brStatus & appState.", delegate
				{
					SetBackupRestoreStates(BackupRestoreStatus.BackupFirstPhase, Microsoft.Office.Server.Search.Administration.SearchApplicationState.Backup, ignoreBackupRestoreStatusFlag: false, ignoreSearchApplicationStateFlag: false);
				}, delegate
				{
					SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
					searchServiceApplication.SetBackupRestoreStates(BackupRestoreStatus.BackupFirstPhase, Microsoft.Office.Server.Search.Administration.SearchApplicationState.Backup, ignoreBackupRestoreStatusFlag: false, ignoreSearchApplicationStateFlag: false);
				}, 3);
				try
				{
					args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_PausingMasterMerge));
					DateTime utcNow = DateTime.UtcNow;
					if (!Pause(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_BACKUP_RESTORE))
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151889u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup failed for search service application '{0}'. Pausing master merge failed.", base.Name);
						Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020937u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.ApplicationPauseFailedExceptionMessage, CultureInfo.CurrentCulture));
						throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.ApplicationPauseFailedExceptionMessage, CultureInfo.CurrentCulture));
					}
					double totalMinutes = DateTime.UtcNow.Subtract(utcNow).TotalMinutes;
					args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_PausingMasterMergeTiming), new object[1] { totalMinutes }));
					Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020938u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupPausedMasterMerge, totalMinutes.ToString(), base.Name, base.Id.ToString());
					try
					{
						utcNow = DateTime.UtcNow;
						try
						{
							Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.StartFirstPhaseBackupChildren(args);
							args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_FirstPhaseStarted_Log));
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020939u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFirstPhaseStarted, base.Name, base.Id.ToString());
							Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.WaitFirstPhaseBackupCompleteChildren(args);
						}
						catch (Exception ex4)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718051639u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Aborting first phase backup for all nodes due to exception: {0}", ex4.ToString());
							Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.AbortBackupChildren(args);
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020940u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), ex4.ToString());
							throw;
						}
						args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_FirstPhaseCompleted_Log), new object[1] { DateTime.UtcNow.Subtract(utcNow).TotalMinutes }));
						Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020941u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFirstPhaseCompleted, base.Name, base.Id.ToString());
						try
						{
							SetBackupRestoreStatus(BackupRestoreStatus.BackupSecondPhase);
						}
						catch (SPUpdatedConcurrencyException ex5)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1702262832u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ignoring exception in SetBackupRestoreStatus: {0}", ex5.ToString());
						}
						args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_PausingCrawlsAndFeeding));
						utcNow = DateTime.UtcNow;
						bihConsumer.Behave("SearchServiceApplication::BackupAfterFirstPhase");
						if (!Pause(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_BACKUP_RESTORE))
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151890u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup failed for search service application '{0}'. Pausing crawls and feeding failed.", base.Name);
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020942u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.ApplicationPauseFailedExceptionMessage, CultureInfo.CurrentCulture));
							throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.ApplicationPauseFailedExceptionMessage, CultureInfo.CurrentCulture));
						}
						totalMinutes = DateTime.UtcNow.Subtract(utcNow).TotalMinutes;
						args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_PausingCrawlsAndFeedingTiming), new object[1] { totalMinutes }));
						Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020943u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupPausedCrawlsAndFeeding, totalMinutes.ToString(), base.Name, base.Id.ToString());
						utcNow = DateTime.UtcNow;
						try
						{
							Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.StartSecondPhaseBackupChildren(args);
							args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_SecondPhaseStarted_Log));
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020944u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupSecondPhaseStarted, base.Name, base.Id.ToString());
							Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.WaitSecondPhaseBackupCompleteChildren(args);
						}
						catch (Exception ex6)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718051640u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Aborting second phase backup for all nodes due to exception: {0}", ex6.ToString());
							Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.AbortBackupChildren(args);
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020945u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupFailed, base.Name, base.Id.ToString(), ex6.ToString());
							throw;
						}
						args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_SecondPhaseCompleted_Log), new object[1] { DateTime.UtcNow.Subtract(utcNow).TotalMinutes }));
						Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020946u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupSecondPhaseCompleted, base.Name, base.Id.ToString());
					}
					finally
					{
						args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_ResumingCrawlsAndFeeding));
						utcNow = DateTime.UtcNow;
						if (!Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_BACKUP_RESTORE, waitForCompletion: false, TimeSpan.Zero))
						{
							flag = false;
							args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_ResumeCrawlsAndFeedingFailed));
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020947u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupResumeCrawlsAndFeedingFailed, base.Name, base.Id.ToString());
						}
						else
						{
							args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_ResumingCrawlsAndFeedingTiming), new object[1] { DateTime.UtcNow.Subtract(utcNow).TotalMinutes }));
						}
					}
				}
				finally
				{
					args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_ResumingMasterMerge));
					DateTime utcNow2 = DateTime.UtcNow;
					if (!Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_BACKUP_RESTORE))
					{
						flag2 = false;
						args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_ResumeMasterMergeFailed));
						Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020948u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupResumeMasterMergeFailed, base.Name, base.Id.ToString());
					}
					else
					{
						args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Backup_ResumingMasterMergeTiming), new object[1] { DateTime.UtcNow.Subtract(utcNow2).TotalMinutes }));
					}
				}
			}
			finally
			{
				try
				{
					if (flag && flag2)
					{
						ResetBackupRestoreStates(BackupRestoreStatus.None, Microsoft.Office.Server.Search.Administration.SearchApplicationState.Backup);
					}
				}
				catch (SPUpdatedConcurrencyException ex7)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1702262835u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Ignoring exception in ResetBackupRestoreStates: {0}", ex7.ToString());
				}
			}
		}
		finally
		{
			searchBackupStatusMonitor.EndBackup();
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747621u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "OnBackup completed for search service application '{0}'.", base.Name);
		return true;
	}

	internal bool OnBackupComplete(SPBackupInformation args)
	{
		args.CurrentProgress = 100;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747622u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "OnBackupComplete completed for search service application '{0}'.", base.Name);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020949u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSABackupCompleted, base.Name, base.Id.ToString());
		return true;
	}

	public void EnsureTopologyInConfigDB()
	{
		SearchAdminDatabase searchAdminDatabase = SearchAdminDatabase;
		if (searchAdminDatabase != null)
		{
			searchAdminDatabase.EnsureTopologyInConfigDB(AdminComponent);
		}
		foreach (AnalyticsReportingStore item in (IEnumerable<AnalyticsReportingStore>)AnalyticsReportingStores)
		{
			SearchAnalyticsReportingDatabase database = item.Database;
			database.EnsureTopologyInConfigDB(item);
		}
		foreach (LinksStore item2 in (IEnumerable<LinksStore>)LinksStores)
		{
			SearchLinksDatabase database2 = item2.Database;
			database2.EnsureTopologyInConfigDB(item2);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1074075u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Ensure topology in config DB started in search service application '{0}'.", base.Name);
		List<ISearchComponent> list = (from c in ActiveTopology.GetComponents()
			where c.GetType() != typeof(Microsoft.Office.Server.Search.Administration.Topology.CrawlComponent)
			orderby c.Name
			select c).ToList();
		int num = EnumerableHelper.Count(list);
		if (backupTopologyComponentsCount != num)
		{
			for (int num2 = 0; num2 < backupTopologyComponentsCount; num2++)
			{
				Microsoft.Office.Server.Search.Administration.BRTopologyComponent child = GetChild<Microsoft.Office.Server.Search.Administration.BRTopologyComponent>(Convert.ToString(num2));
				if (null != child)
				{
					child.Delete();
				}
			}
			backupTopologyComponentsCount = num;
			Update();
		}
		bool flag = false;
		for (int num3 = 0; num3 < backupTopologyComponentsCount; num3++)
		{
			Microsoft.Office.Server.Search.Administration.BRTopologyComponent bRTopologyComponent = GetChild<Microsoft.Office.Server.Search.Administration.BRTopologyComponent>(Convert.ToString(num3));
			if (bRTopologyComponent == null)
			{
				bRTopologyComponent = new Microsoft.Office.Server.Search.Administration.BRTopologyComponent(Convert.ToString(num3), this, (Microsoft.Office.Server.Search.Administration.Topology.Component)list[num3]);
				bRTopologyComponent.Provision();
				bRTopologyComponent.Update();
			}
			bRTopologyComponent.EnsureTopologyInConfigDB((Microsoft.Office.Server.Search.Administration.Topology.Component)list[num3]);
			if (((Microsoft.Office.Server.Search.Administration.Topology.Component)list[num3]).GetType().Name.Equals("IndexComponent"))
			{
				flag = true;
			}
		}
		if (flag)
		{
			Microsoft.Office.Server.Search.Administration.BRIndexComponent child2 = GetChild<Microsoft.Office.Server.Search.Administration.BRIndexComponent>("IndexController");
			if (child2 == null)
			{
				Microsoft.Office.Server.Search.Administration.BRIndexComponent bRIndexComponent = new Microsoft.Office.Server.Search.Administration.BRIndexComponent("IndexController", this);
				bRIndexComponent.Provision();
				bRIndexComponent.Update();
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1074076u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Ensure topology in config DB completed in search application '{0}' and number of topology components'{1}'.", base.Name, backupTopologyComponentsCount);
		if (backupComponentsCount != CrawlComponents.Count)
		{
			for (int num4 = 0; num4 < backupComponentsCount; num4++)
			{
				Microsoft.Office.Server.Search.Administration.BRCrawlComponent child3 = GetChild<Microsoft.Office.Server.Search.Administration.BRCrawlComponent>(num4.ToString());
				if (child3 != null)
				{
					child3.Delete();
				}
			}
			backupComponentsCount = CrawlComponents.Count;
			Update();
		}
		List<CrawlComponent> list2 = new List<CrawlComponent>();
		foreach (CrawlComponent item3 in (IEnumerable<CrawlComponent>)CrawlComponents)
		{
			list2.Add(item3);
		}
		for (int num5 = 0; num5 < backupComponentsCount; num5++)
		{
			Microsoft.Office.Server.Search.Administration.BRCrawlComponent bRCrawlComponent = GetChild<Microsoft.Office.Server.Search.Administration.BRCrawlComponent>(num5.ToString());
			if (bRCrawlComponent == null)
			{
				bRCrawlComponent = new Microsoft.Office.Server.Search.Administration.BRCrawlComponent(num5.ToString(), this, list2[num5]);
				bRCrawlComponent.Provision();
				bRCrawlComponent.Update();
			}
			bRCrawlComponent.EnsureTopologyInConfigDB(list2[num5]);
		}
	}

	private static List<Microsoft.Office.Server.Search.Administration.Topology.Component> ConvertRestoreInfoToSearchComponentList(SPRestoreInformation args)
	{
		List<Microsoft.Office.Server.Search.Administration.Topology.Component> list = new List<Microsoft.Office.Server.Search.Administration.Topology.Component>();
		string key = ((args.RestoreMethod == SPRestoreMethodType.New) ? "SPNewServer" : "SPServer");
		string text = typeof(Microsoft.Office.Server.Search.Administration.Topology.Component).Namespace;
		foreach (SPBackupRestoreObject child in args.Children)
		{
			Microsoft.Office.Server.Search.Administration.BRTopologyComponent bRTopologyComponent = child.IBackupRestore as Microsoft.Office.Server.Search.Administration.BRTopologyComponent;
			if (null != bRTopologyComponent)
			{
				string typeName = text + "." + bRTopologyComponent.CompType;
				Type type = Type.GetType(typeName);
				Microsoft.Office.Server.Search.Administration.Topology.Component component = (Microsoft.Office.Server.Search.Administration.Topology.Component)Activator.CreateInstance(type);
				component.Name = bRTopologyComponent.CompName;
				component.Properties = bRTopologyComponent.ComponentProperties;
				component.ServerName = child.Information.GetParameter(key);
				list.Add(component);
			}
		}
		return list;
	}

	internal bool OnPreRestore(SPRestoreInformation args)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747625u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Entering OnPreRestore for search service application '{0}'.", args.GetParameter("SPName"));
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020950u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreStarted, args.RestoreMethod.ToString().ToLower(), args.GetParameter("SPName"), base.Id.ToString());
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateRestoreTypeForSPFSKU(args.RestoreMethod);
		if (HasFailures(args))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020951u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, args.GetParameter("SPName"), base.Id.ToString(), args.FailureMessage);
			return false;
		}
		args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Restore_StartingSearchServiceInstances_Log));
		List<string> searchServerList = GetSearchServerList(args);
		List<SearchServiceInstance> serviceInstancesOnServers = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesOnServers<SearchServiceInstance>(searchServerList, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoSearchServiceInstanceOnServer));
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(serviceInstancesOnServers);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CompleteSearchServiceInstanceProvisioning(serviceInstancesOnServers, delegate
		{
		});
		try
		{
			if (args.Self.CurrentPhase != SPBackupRestorePhaseType.NotSelected)
			{
				List<Microsoft.Office.Server.Search.Administration.Topology.Component> components = ConvertRestoreInfoToSearchComponentList(args);
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ValidateHostControllerStatusOnSearchHosts(components);
			}
			else
			{
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.ValidateHostControllerStatusForConfigOnlyRestore(searchServerList.FirstOrDefault());
			}
		}
		catch (InvalidOperationException arg)
		{
			args.FailureMessage = $"Hostcontrollers status validation failed. Terminating the restore operation.\n {arg}";
			return false;
		}
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020952u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreProvisionedSearchOnServers, args.GetParameter("SPName"), base.Id.ToString());
		appState = 2;
		brStatus = BackupRestoreStatus.RestoreStart;
		if (args.RestoreMethod == SPRestoreMethodType.Overwrite)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151891u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Removing all old active search components of search service application '{0}'.", args.GetParameter("SPName"));
			if (!Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.DeleteAllActiveNodes(this))
			{
				args.FailureMessage = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_FailedToCleanSSAComponents), args.GetParameter("SPName"));
				return false;
			}
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020953u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreRemovedOldSearchComponents, args.GetParameter("SPName"), base.Id.ToString());
		}
		else if (args.RestoreMethod == SPRestoreMethodType.New)
		{
			applicationName = Guid.NewGuid().ToString();
		}
		AnalyticsJobDefinition.UnregisterJob(this);
		UsageAnalyticsJobDefinition.UnregisterJob(this);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151892u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Unregistered old 'Analytics' & 'UsageAnalytics' jobs of service service application '{0}'.", args.GetParameter("SPName"));
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition job = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStatisticsJobDefinition.GetJob(this);
		if (job != null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6673372u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'ToplogyStatistics' job of search service application '{0}'.", args.GetParameter("SPName"));
			job.Delete();
		}
		Microsoft.Office.Server.Search.Administration.CrawlReportCleanupJobDefinition job2 = Microsoft.Office.Server.Search.Administration.CrawlReportCleanupJobDefinition.GetJob(this);
		if (job2 != null)
		{
			job2.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151893u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'CrawlReportCleanup' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition job3 = Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition.GetJob(this);
		if (job3 != null)
		{
			job3.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151894u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'QueryClassificationDictionaryUpdateTimer' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition job4 = Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition.GetJob(this);
		if (job4 != null)
		{
			job4.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409304u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'CustomDictionaryDeploymentJobDefinition' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition job5 = Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition.GetJob(this);
		if (job5 != null)
		{
			job5.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409305u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'SpellingDictionaryUpdateJobDefinition' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition job6 = Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition.GetJob(this);
		if (job6 != null)
		{
			job6.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678426u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'QuerySuggestionsJobDefinition' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition job7 = Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition.GetJob(this);
		if (job7 != null)
		{
			job7.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409306u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'SpellingCustomizationsUpgradeJobDefinition' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition job8 = Microsoft.Office.Server.Search.Administration.CrawlStoreRebalancerJobDefinition.GetJob(this);
		if (job8 != null)
		{
			job8.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151895u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleted old 'CrawlStoreRebalancer' job of search service application '{0}'.", args.GetParameter("SPName"));
		}
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020954u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreRemovedOldJobDefinitions, args.GetParameter("SPName"), base.Id.ToString());
		base.Status = SPObjectStatus.Offline;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199696u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Set 'offline' status to the search service application '{0}'.", args.GetParameter("SPName"));
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020955u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreSetSSAOffline, args.GetParameter("SPName"), base.Id.ToString());
		searchAdminDatabaseId = Guid.Empty;
		searchSettingsDatabaseId = Guid.Empty;
		brStatus = BackupRestoreStatus.RestoreDataRestore;
		if (args.RestoreMethod == SPRestoreMethodType.Overwrite)
		{
			args.ChangePersistedObjectParentId(SearchService.WebService.Id);
			UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Update : Updates Status, searchAdminDatabaseId & brStatus", Update, delegate
			{
				SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
				searchServiceApplication.Status = SPObjectStatus.Offline;
				searchServiceApplication.searchAdminDatabaseId = Guid.Empty;
				searchServiceApplication.searchSettingsDatabaseId = Guid.Empty;
				searchServiceApplication.brStatus = BackupRestoreStatus.RestoreDataRestore;
				searchServiceApplication.Update();
			}, 10);
			args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Restore_UnprovisioningComponents_Log));
			List<string> list = new List<string>();
			List<Microsoft.Office.Server.Search.Administration.SearchBackupRestoreTimerJob> list2 = new List<Microsoft.Office.Server.Search.Administration.SearchBackupRestoreTimerJob>();
			foreach (SPServiceInstance instance in SearchService.Service.Instances)
			{
				SearchServiceInstance searchServiceInstance = instance as SearchServiceInstance;
				if (searchServiceInstance != null && searchServiceInstance.Status == SPObjectStatus.Online && !list.Contains(searchServiceInstance.Server.Name))
				{
					Microsoft.Office.Server.Search.Administration.SearchBackupRestoreTimerJob searchBackupRestoreTimerJob = new Microsoft.Office.Server.Search.Administration.SearchBackupRestoreTimerJob(searchServiceInstance.Server, applicationName, null, null, Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.UnprovisionComponents);
					Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob.CreateBackupTimerJob(searchBackupRestoreTimerJob);
					list2.Add(searchBackupRestoreTimerJob);
					list.Add(searchServiceInstance.Server.Name);
				}
			}
			foreach (Microsoft.Office.Server.Search.Administration.SearchBackupRestoreTimerJob item in list2)
			{
				try
				{
					Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob.WaitTillTimerJobCompletes(item, null, 0);
				}
				catch (TimeoutException arg2)
				{
					args.FailureMessage = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_ComponentUnprovision_Timeout_Error, CultureInfo.CurrentCulture), item.Server.Name, arg2);
					return false;
				}
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151896u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "OnPreRestore completed for search service application '{0}'", DisplayName);
		return true;
	}

	private static List<string> GetSearchServerList(SPRestoreInformation args)
	{
		string key = ((args.RestoreMethod == SPRestoreMethodType.New) ? "SPNewServer" : "SPServer");
		string key2 = ((args.RestoreMethod == SPRestoreMethodType.New) ? "SPNewLocation" : "SPLocation");
		List<string> list = new List<string>();
		foreach (SPBackupRestoreObject child in args.Children)
		{
			if (child.IBackupRestore is SearchAdminDatabase)
			{
				SPBackupRestoreInformation information = child.Children[0].Information;
				string parameter = information.GetParameter(key);
				if (!list.Contains(parameter))
				{
					list.Add(information.GetParameter(key));
				}
			}
			else
			{
				if (args.Self.CurrentPhase == SPBackupRestorePhaseType.NotSelected)
				{
					continue;
				}
				if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.BRTopologyComponent)
				{
					SPBackupRestoreInformation information2 = child.Information;
					string parameter2 = information2.GetParameter(key);
					if (!string.IsNullOrEmpty(parameter2) && !list.Contains(parameter2))
					{
						list.Add(parameter2);
					}
				}
				else if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.BRCrawlComponent)
				{
					SPBackupRestoreInformation information3 = child.Information;
					string parameter3 = information3.GetParameter(key);
					string parameter4 = information3.GetParameter(key2);
					if (!string.IsNullOrEmpty(parameter3) && !string.IsNullOrEmpty(parameter4) && !list.Contains(parameter3))
					{
						list.Add(parameter3);
					}
				}
			}
		}
		return list;
	}

	internal bool OnPostRestore(SPRestoreInformation args)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747627u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Entering OnPostRestore for search service application '{0}'.", args.GetParameter("SPName"));
		if (HasFailures(args))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020956u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, args.GetParameter("SPName"), base.Id.ToString(), args.FailureMessage);
			return false;
		}
		string text = null;
		UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Update : Updates brStatus.", delegate
		{
			SetBackupRestoreStatus(BackupRestoreStatus.RestoreFixingTopology);
		}, delegate
		{
			SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
			searchServiceApplication.SetBackupRestoreStatus(BackupRestoreStatus.RestoreFixingTopology);
		}, 10);
		args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Restore_UpdatingTopology_Log));
		foreach (SPBackupRestoreObject child in args.Children)
		{
			SearchAdminDatabase adminDB = child.IBackupRestore as SearchAdminDatabase;
			if (adminDB != null)
			{
				UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.SearchAdminDatabase : Updates SearchAdminDatabase.", delegate
				{
					SearchAdminDatabase = adminDB;
				}, delegate
				{
					SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
					searchServiceApplication.SearchAdminDatabase = adminDB;
				}, 3);
				SettingsSearchApi.UpdateConfigurationAfterRestore(applicationName);
				Microsoft.Office.Server.Search.Administration.BRAdminComponent bRAdminComponent = child.Children[0].IBackupRestore as Microsoft.Office.Server.Search.Administration.BRAdminComponent;
				text = bRAdminComponent.ServerName;
				SettingsSearchApi.UpdateAdminComponentAfterRestore(bRAdminComponent.ServerName, bRAdminComponent.IndexLocation);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151897u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Updated admin component (Name : '{0}' , Server : '{1}') for search service application '{2}'.", bRAdminComponent.Name, bRAdminComponent.ServerName, base.Name);
				break;
			}
		}
		configOnlyRestore = false;
		Microsoft.Office.Server.Search.Administration.BRIndexComponent bRIndexComponent = null;
		if (args.Self.CurrentPhase != SPBackupRestorePhaseType.NotSelected)
		{
			AnalyticsReportingDatabaseList.Clear();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2376905u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "AnalyticsReportingDatabaseList Clear for searchApp {0}", base.Name);
			foreach (SPBackupRestoreObject child2 in args.Children)
			{
				SearchGathererDatabase searchGathererDatabase = child2.IBackupRestore as SearchGathererDatabase;
				if (searchGathererDatabase != null && searchGathererDatabase.OldGuid != searchGathererDatabase.Id)
				{
					SettingsSearchApi.UpdateCrawlStoreId(searchGathererDatabase.OldGuid, searchGathererDatabase.Id, searchGathererDatabase.Name);
				}
				Microsoft.Office.Server.Search.Administration.BRCrawlComponent bRCrawlComponent = child2.IBackupRestore as Microsoft.Office.Server.Search.Administration.BRCrawlComponent;
				if (bRCrawlComponent != null)
				{
					SettingsSearchApi.UpdateCrawlComponentAfterRestore(bRCrawlComponent.ComponentGuid, bRCrawlComponent.ServerName, bRCrawlComponent.IndexLocation);
				}
				SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = child2.IBackupRestore as SearchAnalyticsReportingDatabase;
				if (searchAnalyticsReportingDatabase != null)
				{
					if (searchAnalyticsReportingDatabase.OldGuid != searchAnalyticsReportingDatabase.Id)
					{
						SettingsSearchApi.UpdateAnalyticsReportingStoreId(searchAnalyticsReportingDatabase.OldGuid, searchAnalyticsReportingDatabase.Id, searchAnalyticsReportingDatabase.Name);
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2376906u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Updated AnalyticsReportingStoreId {0} (was {1}), for {2}", searchAnalyticsReportingDatabase.Id, searchAnalyticsReportingDatabase.OldGuid, searchAnalyticsReportingDatabase.Name);
					}
					AnalyticsReportingDatabaseList.Add(searchAnalyticsReportingDatabase);
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2376907u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "AnalyticsReportingDatabaseList add DB {0}", searchAnalyticsReportingDatabase.Name);
				}
				SearchLinksDatabase searchLinksDatabase = child2.IBackupRestore as SearchLinksDatabase;
				if (searchLinksDatabase != null && searchLinksDatabase.OldGuid != searchLinksDatabase.Id)
				{
					SettingsSearchApi.UpdateLinksStoreId(searchLinksDatabase.OldGuid, searchLinksDatabase.Id, searchLinksDatabase.Name);
				}
				SearchSettingsDatabase searchSettingsDatabase = child2.IBackupRestore as SearchSettingsDatabase;
				if (searchSettingsDatabase != null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5793504u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchSettingsDatabase set {0}", searchSettingsDatabase.Name);
					SearchSettingsDatabase = searchSettingsDatabase;
				}
				if (bRIndexComponent == null)
				{
					bRIndexComponent = child2.IBackupRestore as Microsoft.Office.Server.Search.Administration.BRIndexComponent;
					if (bRIndexComponent != null)
					{
						args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_FoundInSsaChildren)));
					}
				}
			}
		}
		else
		{
			configOnlyRestore = true;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151898u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating and provisioning search crawl store database for search service application '{0}'.", base.Name);
			SPDatabaseParameters databaseParameters = SPDatabaseParameters.CreateParameters(base.Name + "_CrawlStoreDB", SearchAdminDatabase.NormalizedDataSource, SearchAdminDatabase.Username, SearchAdminDatabase.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
			SearchGathererDatabase searchGathererDatabase2 = SearchGathererDatabase.CreateInstance(SPFarm.Local, databaseParameters);
			searchGathererDatabase2.Provision();
			searchGathererDatabase2.Update();
			AnalyticsReportingDatabaseList.Clear();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151899u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating and provisioning search analytics reporting store database for search service application '{0}'.", base.Name);
			SPDatabaseParameters databaseParameters2 = SPDatabaseParameters.CreateParameters(base.Name + "_AnalyticsReportingStoreDB", SearchAdminDatabase.NormalizedDataSource, SearchAdminDatabase.Username, SearchAdminDatabase.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
			SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase2 = SearchAnalyticsReportingDatabase.CreateNew(SPFarm.Local, databaseParameters2);
			searchAnalyticsReportingDatabase2.Update();
			AnalyticsReportingDatabaseList.Add(searchAnalyticsReportingDatabase2);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151900u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Creating and provisioning search link store database for search service application '{0}'.", base.Name);
			SPDatabaseParameters databaseParameters3 = SPDatabaseParameters.CreateParameters(base.Name + "_LinksStoreDB", SearchAdminDatabase.NormalizedDataSource, SearchAdminDatabase.Username, SearchAdminDatabase.Password, null, SPDatabaseParameterOptions.ResolveNameConflict);
			SearchLinksDatabase searchLinksDatabase2 = SearchLinksDatabase.CreateInstance(SPFarm.Local, databaseParameters3);
			searchLinksDatabase2.Provision();
			searchLinksDatabase2.Update();
			bool flag = SearchAdminDatabase.IsMajorVersion15OrAbove();
			SettingsSearchApi.UpdateAfterConfigRestore(searchGathererDatabase2.Id, searchGathererDatabase2.Name, searchAnalyticsReportingDatabase2.Id, searchAnalyticsReportingDatabase2.Name, searchLinksDatabase2.Id, searchLinksDatabase2.Name, flag, out var _);
			if (flag)
			{
				InitPageImpressionPartitionInfo();
				InitSearchAnalyticsPartitionInfo();
			}
		}
		Invalidate();
		UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Update : Updates brStatus.", delegate
		{
			SetBackupRestoreStatus(BackupRestoreStatus.RestoreUpgrading);
		}, delegate
		{
			SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
			searchServiceApplication.Invalidate();
			searchServiceApplication.SetBackupRestoreStatus(BackupRestoreStatus.RestoreUpgrading);
		}, 10);
		RunPostRestore(args);
		ResetSystemManagerLocations();
		QueryLogSettings.Refresh();
		SearchAnalyticsSettings.Refresh();
		if (args.Self.CurrentPhase != SPBackupRestorePhaseType.NotSelected)
		{
			RestoredSearchTopology(args);
		}
		else if (text != null)
		{
			ActivateDefaultSearchTopology(text);
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1357064u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Config-only restore failed to activate default search Topology in '{0}'.", DisplayName);
		}
		if (!configOnlyRestore)
		{
			if (bRIndexComponent != null)
			{
				bRIndexComponent.DoActualRestore(args, base.Id);
			}
			else
			{
				args.Log(SPBackupRestoreLogSeverity.Warning, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_NoIndexComponent));
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020957u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreNoIndexComponent, base.Name, base.Id.ToString());
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747628u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "OnPostRestore completed for search service application '{0}'.", DisplayName);
		args.CurrentProgress = 100;
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020958u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCompleted, base.Name, base.Id.ToString());
		return true;
	}

	private void ActivateDefaultSearchTopology(string serverName)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1357065u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search Service Application '{0}': Creating default search topology.", base.Name);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology activeTopology = SearchTopologyManager.ActiveTopology;
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)SearchTopologyManager.CreateDefaultTopology(serverName);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020959u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCreatedSearchTopology, searchTopology.TopologyId.ToString(), base.Name, base.Id.ToString());
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1357066u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search Service Application '{0}': Activating default search topology: {1}", base.Name, searchTopology);
		searchTopology.State = SearchTopologyState.Active;
		SearchTopologyManager.Storage.StoreTopology(searchTopology);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1357067u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search Service Application '{0}': Default search topology is active.", base.Name);
		if (activeTopology != null)
		{
			activeTopology.State = SearchTopologyState.Inactive;
			activeTopology.DeleteWithoutSkuValidation();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1357068u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search Service Application '{0}': Deleted existing search topology.", base.Name);
		}
	}

	private void RestoredSearchTopology(SPRestoreInformation args)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1074077u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "OnPostRestore started activation of topology for search service application '{0}'.", DisplayName);
		string key = ((args.RestoreMethod == SPRestoreMethodType.New) ? "SPNewServer" : "SPServer");
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151901u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Creating search topology for search service application '{0}'.", DisplayName);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)CreateTopology();
		foreach (SPBackupRestoreObject child in args.Children)
		{
			Microsoft.Office.Server.Search.Administration.BRTopologyComponent bRTopologyComponent = child.IBackupRestore as Microsoft.Office.Server.Search.Administration.BRTopologyComponent;
			if (bRTopologyComponent != null)
			{
				string text = typeof(Microsoft.Office.Server.Search.Administration.Topology.Component).Namespace;
				string typeName = text + "." + bRTopologyComponent.CompType;
				Type type = Type.GetType(typeName);
				Microsoft.Office.Server.Search.Administration.Topology.Component component = (Microsoft.Office.Server.Search.Administration.Topology.Component)Activator.CreateInstance(type);
				component.Name = bRTopologyComponent.CompName;
				component.Properties = bRTopologyComponent.ComponentProperties;
				component.ServerName = child.Information.GetParameter(key);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151902u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "'{0}' : Adding search component '{1}' in the server '{2}' to the topology.", DisplayName, component.Name, component.ServerName);
				searchTopology.AddComponentWithoutSkuValidation(component);
			}
			Microsoft.Office.Server.Search.Administration.BRCrawlComponent bRCrawlComponent = child.IBackupRestore as Microsoft.Office.Server.Search.Administration.BRCrawlComponent;
			if (null != bRCrawlComponent)
			{
				Microsoft.Office.Server.Search.Administration.Topology.CrawlComponent component2 = new Microsoft.Office.Server.Search.Administration.Topology.CrawlComponent(bRCrawlComponent.ServerName);
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151903u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "'{0}' : Adding search component '{1}' in the server '{2}' to the topology.", DisplayName, bRCrawlComponent.Name, bRCrawlComponent.ServerName);
				searchTopology.AddComponentWithoutSkuValidation(component2);
			}
		}
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020960u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreCreatedSearchTopology, searchTopology.TopologyId.ToString(), base.Name, base.Id.ToString());
		searchTopology.State = SearchTopologyState.Active;
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology2 = ActiveTopology as Microsoft.Office.Server.Search.Administration.Topology.SearchTopology;
		SearchTopologyManager.Storage.StoreTopology(searchTopology);
		if (searchTopology2 != null)
		{
			searchTopology2.State = SearchTopologyState.Inactive;
			SearchTopologyManager.Storage.StoreTopology(searchTopology2);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151904u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "'{0}' : Saved 'Inactive' state to the old active topology in Admin DB.", DisplayName);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151905u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Activating search topology '{0}' for search service application '{1}'.", searchTopology.TopologyId.ToString(), DisplayName);
		searchTopology.Synchronize();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151906u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Activated search topology '{0}' for search service application '{1}'.", searchTopology.TopologyId.ToString(), DisplayName);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1074078u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "OnPostRestore completed activation of topology for search service application '{0}'.", DisplayName);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020961u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreActivatedSearchTopology, searchTopology.TopologyId.ToString(), base.Name, base.Id.ToString());
	}

	public void ReRunPostRestore()
	{
		if (brStatus != BackupRestoreStatus.RestoreUpgrading && brStatus != BackupRestoreStatus.RestorePostUpgrade)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ApplicationNotInRestoringStateExceptionMessage));
		}
		RunPostRestore(null);
		Provision();
		if (brStatus != BackupRestoreStatus.None)
		{
			CompleteRestore();
		}
	}

	private void RunPostRestore(SPRestoreInformation args)
	{
		RunPostRestore(args, deferUpgradeActions: false);
	}

	private void RunPostRestore(SPRestoreInformation args, bool deferUpgradeActions)
	{
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020962u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreUpgradeStarted, base.Name, base.Id.ToString());
		if (args != null)
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Restore_Upgrading_Log));
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151907u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Upgrading search service application '{0}': deferUpgradeActions={1}.", base.Name, deferUpgradeActions);
		}
		if (!deferUpgradeActions)
		{
			SPManager instance = SPManager.Instance;
			instance.RunUpgradeSession(this, bRecursive: true);
		}
		brStatus = BackupRestoreStatus.RestorePostUpgrade;
		new Microsoft.Office.Server.Search.Analytics.AnalysisEngineConfigurationApi(this).PostRestore();
		try
		{
			LoadConfigSettingsFromAdminDB();
			LoadPartitionOptionsFromAdminDB();
		}
		catch (SqlException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731343665u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Loading backup/restore properties from admin DB failed due to exception: {0}", ex.ToString());
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020963u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreFailed, base.Name, base.Id.ToString(), ex.ToString());
			throw;
		}
		if (args != null)
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Restore_Provisioning_Log));
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151936u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Completed upgrading search service application '{0}'.", base.Name);
		}
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020992u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSARestoreUpgradeCompleted, base.Name, base.Id.ToString());
	}

	private void ResetBackupRestoreStates(BackupRestoreStatus br, Microsoft.Office.Server.Search.Administration.SearchApplicationState state)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101666u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Reset backup and restore status : Application '{0}', resetting state {1}, current state {2}", ToString(), br, brStatus);
		SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
		brStatus = br;
		searchServiceApplication.brStatus = br;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101667u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Reset backup and restore application state : Application '{0}', resetting state {1} ({2}), current state {3}", ToString(), state, state.ToString(), appState);
		searchServiceApplication.appState &= (int)(~state);
		searchServiceApplication.Update();
	}

	private void CompleteRestore()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151937u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Completing pending operations for search service application '{0}' after restore.", DisplayName);
		Microsoft.Office.Server.Search.Administration.SearchAdminWebService.EnsureApplication(this, ApplicationPool);
		Microsoft.Office.Server.Search.Administration.SearchApi.AdminComponentInfo adminComponentInfo = SettingsSearchApi.GetAdminComponent();
		Guid guid = adminComponentInfo.desiredServerId;
		if (guid == Guid.Empty)
		{
			SPServer value = base.Farm.Servers.GetValue<SPServer>(adminComponentInfo.desiredServerName);
			if (value == null)
			{
				throw new ArgumentException("ServerName");
			}
			guid = value.Id;
		}
		SettingsSearchApi.WaitForAdminComponentChange(guid, adminComponentInfo.desiredLocalStoragePath);
		int num = 10;
		while (true)
		{
			try
			{
				List<SearchAdminWebServiceInstance> serviceInstancesOnServers = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesOnServers<SearchAdminWebServiceInstance>(new string[1] { adminComponentInfo.desiredServerName }, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceInstanceDoesNotExist));
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(serviceInstancesOnServers);
			}
			catch (SPUpdatedConcurrencyException)
			{
				num--;
				if (num == 0)
				{
					throw;
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3991168u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Handling concurrency exception for search service application '{0}' while provisioning SearchAdminWebService.", DisplayName);
				Thread.Sleep(100);
				continue;
			}
			break;
		}
		if (!configOnlyRestore)
		{
			RestoreQscProperties();
			RestoreLingComponentsStatusProperties();
			RestoreRecommendationsProperties();
			Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition job = Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition.GetJob(this);
			if (job != null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393037u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Scheduling spelling dictionary update job");
				try
				{
					job.RunNow();
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2380737u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Successfully scheduled spelling dictionary update job");
				}
				catch (Exception ex2)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393038u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to schedule Spelling Dictionary Update timer job: {0}, continuing anyway.", ex2);
				}
			}
			else
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393039u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to acquire spelling dictionary update job!");
			}
		}
		num = 0;
		while (true)
		{
			try
			{
				ResetBackupRestoreStates(BackupRestoreStatus.None, Microsoft.Office.Server.Search.Administration.SearchApplicationState.Restore);
			}
			catch (SPUpdatedConcurrencyException ex3)
			{
				num++;
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101696u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SPUpdatedConcurrencyException occurred.\n{0} Retrying'(Iteration-{2})' to store persisted object '{1}'", ex3.StackTrace, ToString(), num);
				if (num > 10)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101697u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Exceeded the maximum retry count, throwing the SPUpdatedConcurrencyException {0}", ex3.StackTrace);
					throw;
				}
				continue;
			}
			break;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151938u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search service application '{0}' is ready to function after restore.", DisplayName);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020993u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSAPostRestoreSSAReadyToFunction, base.Name, base.Id.ToString());
	}

	internal bool SaveQscProperties(QuerySpellingCorrectionProperties qscProperties = null)
	{
		if (qscProperties == null)
		{
			qscProperties = new QuerySpellingCorrectionProperties(this);
			if (qscProperties.FailedToRetrieve)
			{
				return false;
			}
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "QscContentAlignmentEnabled", qscProperties.ContentAlignmentEnabled);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "QscMaxDictionarySize", qscProperties.MaxDictionarySize);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "QscMaxProcessingTime", qscProperties.MaxProcessingTime.ToString());
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "QscDiacriticsInSuggestionsEnabled", qscProperties.DiacriticsInSuggestionsEnabled);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "QscTermFrequencyThreshold", qscProperties.TermFrequencyThreshold);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "QscSecurityTrimmingEnabled", qscProperties.SecurityTrimmingEnabled);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "QscSpellingDictionary", qscProperties.SpellingDictionary.ToString());
		return true;
	}

	private void RestoreQscProperties()
	{
		if (!IsAdminDBOnline)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861534u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to restore query spelling correction properties!");
			return;
		}
		bool boolVal = false;
		int intVal = 0;
		string strVal = string.Empty;
		bool boolVal2 = false;
		int intVal2 = 0;
		bool boolVal3 = false;
		string strVal2 = string.Empty;
		QuerySpellingCorrectionProperties querySpellingCorrectionProperties = new QuerySpellingCorrectionProperties(this);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "QscContentAlignmentEnabled", ref boolVal) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "QscMaxDictionarySize", ref intVal) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "QscMaxProcessingTime", ref strVal) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "QscDiacriticsInSuggestionsEnabled", ref boolVal2) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "QscTermFrequencyThreshold", ref intVal2) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "QscSecurityTrimmingEnabled", ref boolVal3) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "QscSpellingDictionary", ref strVal2))
		{
			querySpellingCorrectionProperties.ContentAlignmentEnabled = boolVal;
			querySpellingCorrectionProperties.MaxDictionarySize = intVal;
			querySpellingCorrectionProperties.MaxProcessingTime = TimeSpan.Parse(strVal, CultureInfo.InvariantCulture);
			querySpellingCorrectionProperties.DiacriticsInSuggestionsEnabled = boolVal2;
			querySpellingCorrectionProperties.TermFrequencyThreshold = intVal2;
			querySpellingCorrectionProperties.SecurityTrimmingEnabled = boolVal3;
			querySpellingCorrectionProperties.SpellingDictionary = (SpellingDictionaryType)Enum.Parse(typeof(SpellingDictionaryType), strVal2, ignoreCase: true);
			try
			{
				querySpellingCorrectionProperties.UpdateProperties();
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861535u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not persist restored spelling correction properties: {0}", ex.Message);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861536u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Restored query spelling correction properties: {0}", querySpellingCorrectionProperties);
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861537u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not retrieve all query spelling correction properties!");
		}
	}

	internal bool SaveLingComponentsStatusProperties(LinguisticComponentsStatusProperties lingComponentsStatusProperties = null)
	{
		if (lingComponentsStatusProperties == null)
		{
			lingComponentsStatusProperties = new LinguisticComponentsStatusProperties(this);
			if (lingComponentsStatusProperties.FailedToRetrieve)
			{
				return false;
			}
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "LingComponentsThesaurusEnabled", lingComponentsStatusProperties.ThesaurusEnabled);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "LingComponentsStemmingEnabled", lingComponentsStatusProperties.StemmingEnabled);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "LingComponentsQuerySpellingEnabled", lingComponentsStatusProperties.QuerySpellingEnabled);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "LingComponentsEntityExtractionEnabled", lingComponentsStatusProperties.EntityExtractionEnabled);
		return true;
	}

	private void RestoreLingComponentsStatusProperties()
	{
		if (!IsAdminDBOnline)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101699u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to restore linguistic components status properties!");
			return;
		}
		bool boolVal = false;
		bool boolVal2 = false;
		bool boolVal3 = false;
		bool boolVal4 = false;
		LinguisticComponentsStatusProperties linguisticComponentsStatusProperties = new LinguisticComponentsStatusProperties(this);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "LingComponentsThesaurusEnabled", ref boolVal) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "LingComponentsStemmingEnabled", ref boolVal2) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "LingComponentsQuerySpellingEnabled", ref boolVal3) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "LingComponentsEntityExtractionEnabled", ref boolVal4))
		{
			linguisticComponentsStatusProperties.ThesaurusEnabled = boolVal;
			linguisticComponentsStatusProperties.StemmingEnabled = boolVal2;
			linguisticComponentsStatusProperties.QuerySpellingEnabled = boolVal3;
			linguisticComponentsStatusProperties.EntityExtractionEnabled = boolVal4;
			try
			{
				linguisticComponentsStatusProperties.UpdateProperties();
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101700u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not persist restored linguistic components status properties: {0}", ex.Message);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101701u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Restored linguistic components status properties: {0}", linguisticComponentsStatusProperties);
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101702u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not retrieve all linguistic components status properties!");
		}
	}

	private bool SaveRecommendationsProperties()
	{
		RecommendationsProperties recommendationsProperties = new RecommendationsProperties(this);
		if (recommendationsProperties.FailedToRetrieve)
		{
			return false;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2214100u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "GOT RecommendationsProperties: {0}", recommendationsProperties);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "RecsSecurityTrimmingEnabled", recommendationsProperties.SecurityTrimmingEnabled);
		return true;
	}

	private void RestoreRecommendationsProperties()
	{
		if (!IsAdminDBOnline)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2214101u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to restore recommendations properties!");
			return;
		}
		bool boolVal = false;
		RecommendationsProperties recommendationsProperties = new RecommendationsProperties(this);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "RecsSecurityTrimmingEnabled", ref boolVal))
		{
			recommendationsProperties.SecurityTrimmingEnabled = boolVal;
			try
			{
				recommendationsProperties.UpdateProperties();
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2214102u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not persist restored recommendations properties: {0}", ex.Message);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2214103u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Restored recommendation properties: {0}", recommendationsProperties);
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2214104u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not retrieve all recommendations properties!");
		}
	}

	public static bool HasFailures(SPBackupRestoreInformation info)
	{
		if (info.IsFailure)
		{
			return true;
		}
		foreach (SPBackupRestoreObject child in info.Children)
		{
			if (HasFailures(child.Information))
			{
				return true;
			}
		}
		return false;
	}

	internal void InitPageImpressionPartitionInfo()
	{
		QueryLogSettings.InitPartitions();
	}

	public bool IsQuerySuggestionEnabled(SearchObjectOwner owner)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetQuerySuggestionsSettings");
		sqlCommand.CommandTimeout = 0;
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = owner.SPWebId;
		sqlCommand.Parameters.Add("@Enabled", SqlDbType.Bit).Direction = ParameterDirection.Output;
		SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
		return (bool)sqlCommand.Parameters["@Enabled"].Value;
	}

	public void SetQuerySuggestionEnabled(SearchObjectOwner owner, bool fEnabled)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetQuerySuggestionsSettings");
		sqlCommand.CommandTimeout = 0;
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = owner.SPWebId;
		sqlCommand.Parameters.Add("@Enabled", SqlDbType.Bit).Value = fEnabled;
		SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void Synchronize()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1701209649u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "search application {0}: synchronizing", base.Name);
		if (!AdminComponent.Initialized)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020994u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_SynchronizeSkipped, base.Id.ToString(), base.Name);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1701209650u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "search application {0}: warning: synchronize called before the admin component was initialized", base.Name);
			return;
		}
		if (AdminComponent.Server != SearchServiceInstance.Local)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020995u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_SynchronizeSkipped, base.Id.ToString(), base.Name);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1701209651u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "search application {0}: warning: synchronize called on a non-admin server (proper admin server is {1})", base.Name, AdminComponent.Server.Name);
			return;
		}
		Exception ex = null;
		try
		{
			SynchronizeDefaultContentSources();
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex4)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719101753u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "search application {0}: synchronization of default content sources failed: {1}", DisplayName, ex4);
			if (ex == null)
			{
				ex = ex4;
			}
		}
		try
		{
			UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.Synchronize : EnsureTopologyInConfigDB", EnsureTopologyInConfigDB, delegate
			{
				SearchServiceApplication searchServiceApplication2 = Clone() as SearchServiceApplication;
				searchServiceApplication2.EnsureTopologyInConfigDB();
				searchServiceApplication2.Update();
			}, 3);
			if (BackupIsRunning)
			{
				Microsoft.Office.Server.Search.Administration.SearchBackupStatusMonitor searchBackupStatusMonitor = Microsoft.Office.Server.Search.Administration.SearchBackupStatusMonitor.Create(this);
				if (!searchBackupStatusMonitor.IsBackupRunning())
				{
					if (brStatus != BackupRestoreStatus.BackupNotRunningCleanup)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209415u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "'{0}' : Resetting flags before start the backup cleanup task.", base.Name);
						if (backupCleanupStatus != BackupCleanupStatus.None)
						{
							SetBackupCleanupStatus(BackupCleanupStatus.None);
						}
						try
						{
							SetBackupRestoreStatus(BackupRestoreStatus.BackupNotRunningCleanup);
						}
						catch (SPUpdatedConcurrencyException ex5)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209416u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "'{0}' : SPUpdatedConcurrencyException occurred while trying to call SetBackupRestoreStatus before start backup cleanup task. {1}", base.Name, ex5.ToString());
							SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
							searchServiceApplication.SetBackupRestoreStatus(BackupRestoreStatus.BackupNotRunningCleanup);
						}
					}
					if (brStatus == BackupRestoreStatus.BackupNotRunningCleanup)
					{
						RunBackupCleanupTask();
					}
				}
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex8)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102001u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "search application {0}: synchronization of backup config failed: {1}", DisplayName, ex8);
			if (ex == null)
			{
				ex = ex8;
			}
		}
		try
		{
			if (!SearchTopologyManager.IsTopologyActivationInProgress && ActiveTopology.State == SearchTopologyState.Deactivating)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151939u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Search application {0}: Bad topology state after a SQL operation failure detected.", base.Name);
				TryHealTopologyState();
			}
		}
		catch (Exception ex9)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151940u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Search application {0}: recovering from invalid topology state after SQL failure failed", DisplayName);
			if (ex == null)
			{
				ex = ex9;
			}
		}
		if (ex != null)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3020996u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_SSA_SynchronizeFailed, base.Id.ToString(), base.Name);
			throw ex;
		}
		if (NeedsStoreInAdminDB)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731343666u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "search application {0}: stored configuration properties for backup/restore in adminDB", base.Name);
			StoreConfigurationSettingsInAdminDB(checkPerPropertyFlag: false);
			NeedsStoreInAdminDB = false;
			base.Update();
		}
	}

	private void TryHealTopologyState()
	{
		if (!Monitor.TryEnter(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.StaticMutex))
		{
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151941u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Search application {0}: Lock acquired and proceeding with fixing the invalid topology state after SQL operation failure", DisplayName);
		try
		{
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo instance = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(this);
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = instance.PreviousTopology as Microsoft.Office.Server.Search.Administration.Topology.SearchTopology;
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology2 = instance.ActivatingTopology as Microsoft.Office.Server.Search.Administration.Topology.SearchTopology;
			if (searchTopology == null || searchTopology2 == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2472065u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Unable to fix Invalid topology state after SQL operation failure. Will retry again");
			}
			else if (instance.ActivationFailurePoint >= SearchTopologyActivationMarkers.IndexRedistributeDataCommitReady)
			{
				SearchTopologyManager.SetTopologyState(searchTopology, searchTopology2, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Success);
			}
			else
			{
				SearchTopologyManager.SetTopologyState(searchTopology, searchTopology2, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Revert);
			}
		}
		finally
		{
			Monitor.Exit(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.StaticMutex);
		}
	}

	internal void Reset(bool disableAlerts)
	{
		Reset(disableAlerts, ignoreUnreachableServer: false);
	}

	public void Reset(bool disableAlerts, bool ignoreUnreachableServer)
	{
		DemandAdministrationAccess(SPCentralAdministrationRights.Write);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			try
			{
				try
				{
					SearchApi.ResetApp();
					SearchApi.PauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_INDEX_RESET);
					SearchApi.ResetCeres();
					ResetTopology();
					SearchApi.PostReset();
				}
				catch (WebException ex)
				{
					if (!ignoreUnreachableServer)
					{
						throw;
					}
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747636u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Unable to reset Search application '{0}': unable to connect to the server; ignoring. {1}", base.Name, ex.ToString());
				}
				if (AlertsEnabled && disableAlerts)
				{
					AlertsEnabled = false;
					try
					{
						Update();
						return;
					}
					catch (SPUpdatedConcurrencyException)
					{
						SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
						searchServiceApplication.AlertsEnabled = false;
						searchServiceApplication.Update();
						return;
					}
				}
			}
			finally
			{
				SearchApi.ResumeSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_INDEX_RESET, this);
				int integerProperty = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIntegerProperty(this, "ResetCounter", 0);
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "ResetCounter", integerProperty + 1);
			}
		});
	}

	private void ResetTopology()
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(this);
		partitionChangeController.ClearStateForSearchApplicationReset();
		foreach (AnalyticsReportingStore item in (IEnumerable<AnalyticsReportingStore>)AnalyticsReportingStores)
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_Reset_AnalyticsReportingDB");
			sqlCommand.CommandTimeout = 0;
			sqlCommand.CommandType = CommandType.StoredProcedure;
			item.Database.SqlSession.ExecuteNonQuery(sqlCommand);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1668246u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Preparing to truncate LinksStore databases in response to reset SSA");
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(this);
		foreach (SearchLinksDatabase databasePartition in searchAnalyticsApi.GetDatabasePartitions())
		{
			try
			{
				searchAnalyticsApi.TruncateDatabase(databasePartition);
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1668247u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Failed to truncate link database {0}: {1}", databasePartition.Name, ex.Message);
				throw;
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1668248u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "LinksStore databases truncated in response to reset SSA");
	}

	internal bool SetRequestToPauseSearchApplication(int reason, bool bCanWait)
	{
		return SearchApi.SetRequestToPauseSearchApplication((Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason)reason, bCanWait);
	}

	internal bool HasPotentiallyUnrespondingComponents()
	{
		DateTime dateTime = DateTime.UtcNow - TimeSpan.FromMinutes(10.0);
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)CrawlComponents)
		{
			if (item.State != CrawlComponentState.Disabled && item.State != CrawlComponentState.Uninitialized && item.ReportTime < dateTime)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1913925u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Crawl component {0} is not responding, last report time is {1}", item.Number, item.ReportTime);
				return true;
			}
		}
		return false;
	}

	private bool SetRequestToPauseIndexController(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason)
	{
		return SearchApi.SetIndexStatusChangeRequest(haveResetRequest: false, havePauseRequest: true, haveResumeRequest: false, level, (int)reason);
	}

	private bool SetRequestToResumeIndexController(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reasons)
	{
		return SearchApi.SetIndexStatusChangeRequest(haveResetRequest: false, havePauseRequest: false, haveResumeRequest: true, level, reasons);
	}

	private bool IsIndexControllerPaused(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reasons)
	{
		return SearchApi.IsIndexPauseCompleted(level, reasons);
	}

	private bool IsIndexControllerResumed(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reasons)
	{
		return SearchApi.IsIndexResumeCompleted(level, reasons);
	}

	public bool Pause()
	{
		return PauseInternal(pauseApplication: true, allowLongerWait: false);
	}

	public bool PauseCrawler()
	{
		return PauseInternal(pauseApplication: false, allowLongerWait: true);
	}

	private bool PauseInternal(bool pauseApplication, bool allowLongerWait)
	{
		bihConsumer.Behave("SearchServiceApplication::ExternalPause");
		bool retval = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			if (!SearchApi.SetRequestToPauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_EXTERNAL_REQUEST, canWait: true))
			{
				retval = false;
			}
			else
			{
				DateTime dateTime = ((!allowLongerWait) ? (DateTime.UtcNow + TimeSpan.FromMinutes(10.0)) : (DateTime.UtcNow + TimeSpan.FromMinutes(90.0)));
				bool flag = false;
				while (!flag)
				{
					flag = SearchApi.IsSearchApplicationPaused();
					if (flag || (!allowLongerWait && HasPotentiallyUnrespondingComponents()) || DateTime.UtcNow > dateTime)
					{
						break;
					}
					Thread.Sleep(10000);
				}
				if (!flag)
				{
					if (allowLongerWait)
					{
						SearchApi.SetRequestToResumeSearchApplication(128, canWait: true);
					}
					retval = false;
				}
				else if (pauseApplication)
				{
					int pauseCrawlsReasons = SearchApi.GetPauseCrawlsReasons();
					retval = PauseComponents(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_EXTERNAL_REQUEST, pauseCrawlsReasons);
				}
				else
				{
					retval = true;
				}
			}
		});
		return retval;
	}

	public bool PauseForIndexRepartitioning()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488151u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Pause for index repartitioning called.");
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488153u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Calling Search Application pause for reason index repartitioning.");
		bool flag = Pause(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_INDEX_REPARTITIONING);
		if (flag)
		{
			int num = 3;
			while (true)
			{
				try
				{
					SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
					searchServiceApplication.appState |= 128;
					searchServiceApplication.Update();
				}
				catch (SPUpdatedConcurrencyException)
				{
					num--;
					if (num == 0)
					{
						throw;
					}
					continue;
				}
				break;
			}
		}
		return flag;
	}

	public bool ResumeAfterIndexRepartitioning()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488154u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Resume after index repartitioning called.");
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488156u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Calling Search Application resume for reason index repartitioning.");
		bool flag = Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_INDEX_REPARTITIONING);
		if (flag)
		{
			ResetApplicationState(Microsoft.Office.Server.Search.Administration.SearchApplicationState.RepartitioningIndex);
		}
		return flag;
	}

	internal bool Pause(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason)
	{
		bihConsumer.Behave("SearchServiceApplication::InternalPause");
		if (level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS)
		{
			SearchApi.PauseSearchApplication(reason);
		}
		int pauseCrawlsReasons = SearchApi.GetPauseCrawlsReasons();
		return PauseComponents(level, reason, pauseCrawlsReasons);
	}

	internal bool PauseComponents(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason, int currentReasons)
	{
		if (level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS && currentReasons == (int)reason)
		{
			List<string> list = new List<string>();
			list.Add("AnalysisEngineComponent");
			list.Add("ContentTransformation/ContentEngine");
			list.Add("InteractionEngine");
			List<string> list2 = list;
			TimeSpan retryTimeout = TimeSpan.FromMinutes(15.0);
			foreach (string item in list2)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365003u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Pausing management agent {0}", item);
				try
				{
					if (item == "AnalysisEngineComponent")
					{
						RetryWhileNoEndPoint(delegate(IPauseResumeManagementAgent agent)
						{
							agent.Pause();
						}, item, retryTimeout, 15000, 180000, 300000, catchAll: true);
					}
					else
					{
						RetryWhileNoEndPoint(delegate(IPauseResumeManagementAgent agent)
						{
							agent.Pause();
						}, item, retryTimeout, 15000, 180000);
					}
				}
				catch (Exception ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1950113u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Failed to pause management agent {0}: {1}", item, ex);
					return false;
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1950114u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Paused management agent {0}", item);
			}
		}
		DateTime utcNow = DateTime.UtcNow;
		DateTime endWaitTime = utcNow.AddHours(1.0);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1598871u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Pause_IndexComponent_InitiatePause)));
		if (!SetRequestToPauseIndexController(level, reason))
		{
			return false;
		}
		if (!IndexPauseRemaining(endWaitTime, out var remainingTime, Microsoft.Office.Server.Search.LocStringId.Pause_IndexComponent_PauseFailed))
		{
			return false;
		}
		bool flag = false;
		int num = 1;
		while (!flag)
		{
			flag = IsIndexControllerPaused(level, (int)reason);
			if (!flag)
			{
				int val = num * 15000;
				val = Math.Min(val, 60000);
				Thread.Sleep(val);
				if (!IndexPauseRemaining(endWaitTime, out remainingTime, Microsoft.Office.Server.Search.LocStringId.Pause_IndexComponent_PauseFailed))
				{
					return false;
				}
			}
			num++;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2115779u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Pausing index with level {0} and reason {1} completed in {2} minutes.", level, reason, DateTime.UtcNow.Subtract(utcNow).TotalMinutes);
		return true;
	}

	private bool IndexPauseRemaining(DateTime endWaitTime, out TimeSpan remainingTime, Microsoft.Office.Server.Search.LocStringId pauseResumeStr)
	{
		remainingTime = endWaitTime - DateTime.UtcNow;
		if (remainingTime.TotalMilliseconds < 0.0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1598872u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(pauseResumeStr)));
			return false;
		}
		return true;
	}

	public bool Resume()
	{
		return ResumeInternal(resumeApplication: true);
	}

	public bool ResumeCrawler()
	{
		return ResumeInternal(resumeApplication: false);
	}

	internal bool ResumeInternal(bool resumeApplication)
	{
		bool retval = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			retval = Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_EXTERNAL_REQUEST, resumeApplication);
		});
		return retval;
	}

	internal bool Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason, bool resumeApplication = true)
	{
		if (resumeApplication)
		{
			int pauseCrawlsReasons = SearchApi.GetPauseCrawlsReasons();
			if (!ResumeComponents(level, (int)reason, pauseCrawlsReasons))
			{
				return false;
			}
		}
		if (level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS)
		{
			return SearchApi.ResumeSearchApplication(reason, this);
		}
		return true;
	}

	internal bool Resume(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason, bool waitForCompletion, TimeSpan waitTimeout)
	{
		int pauseCrawlsReasons = SearchApi.GetPauseCrawlsReasons();
		if (!ResumeComponents(level, (int)reason, pauseCrawlsReasons))
		{
			return false;
		}
		if (level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS)
		{
			if (!SearchApi.SetRequestToResumeSearchApplication((int)reason, canWait: true))
			{
				return false;
			}
			if (waitForCompletion)
			{
				Microsoft.Office.Server.Search.Administration.CatalogPauseTimeout catalogPauseTimeout = new Microsoft.Office.Server.Search.Administration.CatalogPauseTimeout(waitTimeout);
				catalogPauseTimeout.Start();
				while (!SearchApi.IsSearchApplicationResumed((int)reason))
				{
					catalogPauseTimeout.WaitAndThrowIfTimeout();
				}
			}
		}
		return true;
	}

	private bool ResumeIndex(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reason)
	{
		DateTime utcNow = DateTime.UtcNow;
		DateTime endWaitTime = utcNow.AddHours(1.0);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1598875u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Pause_IndexComponent_InitiateResume)));
		if (!SetRequestToResumeIndexController(level, reason))
		{
			return false;
		}
		if (!IndexPauseRemaining(endWaitTime, out var remainingTime, Microsoft.Office.Server.Search.LocStringId.Pause_IndexComponent_ResumeFailed))
		{
			return false;
		}
		bool flag = false;
		int num = 1;
		while (!flag)
		{
			flag = IsIndexControllerResumed(level, reason);
			if (!flag)
			{
				int val = num * 15000;
				val = Math.Min(val, 60000);
				Thread.Sleep(val);
				if (!IndexPauseRemaining(endWaitTime, out remainingTime, Microsoft.Office.Server.Search.LocStringId.Pause_IndexComponent_ResumeFailed))
				{
					return false;
				}
			}
			num++;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2115780u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Resuming index with level {0} and reason {1} completed in {2} minutes.", level, reason, DateTime.UtcNow.Subtract(utcNow).TotalMinutes);
		return true;
	}

	private bool ResumeComponents(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reason, int currentReasons)
	{
		if (!ResumeIndex(level, reason))
		{
			return false;
		}
		if (level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS && currentReasons == reason)
		{
			List<string> list = new List<string>();
			list.Add("AnalysisEngineComponent");
			list.Add("ContentTransformation/ContentEngine");
			list.Add("InteractionEngine");
			List<string> list2 = list;
			TimeSpan retryTimeout = TimeSpan.FromMinutes(15.0);
			foreach (string item in list2)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365004u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Resuming management agent {0}", item);
				try
				{
					if (item == "AnalysisEngineComponent")
					{
						RetryWhileNoEndPoint(delegate(IPauseResumeManagementAgent agent)
						{
							agent.Resume();
						}, item, retryTimeout, 15000, 180000, 300000, catchAll: true);
					}
					else
					{
						RetryWhileNoEndPoint(delegate(IPauseResumeManagementAgent agent)
						{
							agent.Resume();
						}, item, retryTimeout, 15000, 180000);
					}
				}
				catch (Exception ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1950115u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "Failed to resume management agent {0}: {1}", item, ex);
					return false;
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1950144u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Resumed management agent {0}", item);
			}
		}
		return true;
	}

	private void RetryWhileNoEndPoint(Action<IPauseResumeManagementAgent> action, string agentName, TimeSpan retryTimeout, int constSleepTimeMs, int constMaxSleepTimeMs, int operationTimeoutMs = 60000, bool catchAll = false)
	{
		Exception ex = null;
		DateTime utcNow = DateTime.UtcNow;
		SystemClient systemClient = null;
		int num = 1;
		while (DateTime.UtcNow - utcNow < retryTimeout)
		{
			try
			{
				systemClient = GetSystemClient();
				IPauseResumeManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<IPauseResumeManagementAgent>(systemClient.NodeName, agentName);
				((IContextChannel)managementAgentClient).OperationTimeout = TimeSpan.FromMilliseconds(operationTimeoutMs);
				action(managementAgentClient);
				return;
			}
			catch (ControllerException ex2)
			{
				ex = ex2;
			}
			catch (EndpointNotFoundException ex3)
			{
				ex = ex3;
			}
			catch (ServerTooBusyException ex4)
			{
				ex = ex4;
			}
			catch (InvalidOperationException ex5)
			{
				ex = ex5;
			}
			catch (TimeoutException ex6)
			{
				ex = ex6;
			}
			catch (FaultException ex7)
			{
				if (!catchAll)
				{
					throw ex7.PreserveStackTrace();
				}
				ex = ex7;
			}
			catch (CommunicationException ex8)
			{
				ex = ex8;
			}
			catch (Exception ex9)
			{
				if (!catchAll)
				{
					throw;
				}
				ex = ex9;
			}
			finally
			{
				systemClient?.Disconnect();
			}
			int val = num * constSleepTimeMs;
			val = Math.Min(val, constMaxSleepTimeMs);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625110u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Connection problems with the management agent '{0}'. Sleeping {1} ms before next retry.", agentName, val);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5625111u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Exception from WCF connection/call: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
			Thread.Sleep(val);
			num++;
		}
		throw ex.PreserveStackTrace();
	}

	public bool ForceResume(int reasons)
	{
		int pauseCrawlsReasons = SearchApi.GetPauseCrawlsReasons();
		if (!ResumeComponents(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, reasons, pauseCrawlsReasons))
		{
			return false;
		}
		if (!SearchApi.SetRequestToResumeSearchApplication(reasons, canWait: true))
		{
			return false;
		}
		bool flag = false;
		while (!flag)
		{
			Thread.Sleep(10000);
			flag = SearchApi.IsSearchApplicationResumed(reasons);
		}
		if (!ResumeComponents(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE, reasons, pauseCrawlsReasons))
		{
			return false;
		}
		return true;
	}

	public int IsPaused()
	{
		return SearchApi.GetPauseCrawlsReasons();
	}

	public void SetCrawlAccountMasterKey(string masterKey)
	{
		if (string.IsNullOrEmpty(masterKey))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747637u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SetCrawlAccountMasterKey : masterKey can not be empty string");
			throw new ArgumentException("masterKey");
		}
		if (masterKey.Length > 1048575)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6050137u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SetCrawlAccountMasterKey : masterKey can not be longer than {0}", 1048575);
			throw new ArgumentException("masterKey");
		}
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		if (current == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AccessDenied));
		}
		WindowsPrincipal windowsPrincipal = new WindowsPrincipal(current);
		if (windowsPrincipal == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AccessDenied));
		}
		if (!windowsPrincipal.IsInRole(WindowsBuiltInRole.Administrator))
		{
			IntPtr token = current.Token;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747638u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "User {0} was denied access to SetCrawlAccountMasterKey.", token.ToString());
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AccessDenied));
		}
		CrawlAccountMasterKey = masterKey;
		Update();
	}

	public void SetProperty(string propertyName, object value)
	{
		if (!SearchApi.SetProperty(propertyName, value))
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_ServiceIsOffline));
		}
	}

	public object GetProperty(string propertyName)
	{
		return SearchApi.GetProperty(propertyName);
	}

	internal object TryGetProperty(string propertyName)
	{
		try
		{
			return SearchApi.GetProperty(propertyName);
		}
		catch (FileNotFoundException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7620610u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "Property {0} does not exist. Exception: '{1}'", propertyName, ex.ToString());
		}
		catch (FaultException<ExceptionDetail> ex2)
		{
			if (!ex2.Detail.Type.Contains(typeof(FileNotFoundException).Name))
			{
				throw;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7620611u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "Property {0} does not exist. Exception: '{1}'", propertyName, ex2.ToString());
		}
		return null;
	}

	internal string GetPropertyAccessName(string propertyName)
	{
		return ApplicationName + "\\CatalogNames\\" + propertyName;
	}

	public void ReEncryptExistingPasswords(string oldMasterKey)
	{
		if (string.IsNullOrEmpty(oldMasterKey))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747639u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "ReEncryptExistingPasswords : masterKey can not be empty string");
			throw new ArgumentException("masterKey");
		}
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		if (current == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AccessDenied));
		}
		WindowsPrincipal windowsPrincipal = new WindowsPrincipal(current);
		if (windowsPrincipal == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AccessDenied));
		}
		if (!windowsPrincipal.IsInRole(WindowsBuiltInRole.Administrator))
		{
			IntPtr token = current.Token;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747640u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "User {0} was denied access to ReEncryptExistingPasswords.", token.ToString());
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AccessDenied));
		}
		SearchApi.ReEncryptExistingPasswords(oldMasterKey);
	}

	internal bool SetRequestToResumeSearchApplication(int reason, bool bCanWait)
	{
		return SearchApi.SetRequestToResumeSearchApplication(reason, bCanWait);
	}

	internal void SetRequestToResumeSearchApplication()
	{
		SearchApi.SetRequestToResumeSearchApplication();
	}

	internal bool SetRequestResetSearchApplication(bool bCanWait)
	{
		return SearchApi.SetRequestResetSearchApplication(bCanWait);
	}

	internal bool IsSearchApplicationPaused()
	{
		return SearchApi.IsSearchApplicationPaused();
	}

	internal bool IsSearchApplicationResumed()
	{
		return SearchApi.IsSearchApplicationResumed();
	}

	internal void SetPluggableSecurityTrimmers(List<int> pluggableSecurityTrimmerIds, List<string> pluggableSecurityTrimmerTypeNames, List<string> pluggableSecurityTrimmerProperties, List<bool> pluggableSecurityTrimmerIsPrePhase)
	{
		if (pluggableSecurityTrimmerIds == null)
		{
			throw new ArgumentNullException("pluggableSecurityTrimmerIds");
		}
		if (pluggableSecurityTrimmerTypeNames == null)
		{
			throw new ArgumentNullException("pluggableSecurityTrimmerTypeNames");
		}
		if (pluggableSecurityTrimmerProperties == null)
		{
			throw new ArgumentNullException("pluggableSecurityTrimmerProperties");
		}
		if (pluggableSecurityTrimmerIsPrePhase == null)
		{
			throw new ArgumentNullException("pluggableSecurityTrimmerIsPrePhase");
		}
		if (pluggableSecurityTrimmerIds.Count != pluggableSecurityTrimmerProperties.Count)
		{
			throw new ArgumentException("pluggableSecuritryTrimmerProperties");
		}
		if (pluggableSecurityTrimmerIds.Count != pluggableSecurityTrimmerTypeNames.Count)
		{
			throw new ArgumentException("pluggableSecuritryTrimmerTypeNames");
		}
		PluggableSecurityTrimmerIds = pluggableSecurityTrimmerIds;
		PluggableSecurityTrimmerTypeNames = pluggableSecurityTrimmerTypeNames;
		PluggableSecurityTrimmerProperties = pluggableSecurityTrimmerProperties;
		PluggableSecurityTrimmerIsPrePhase = pluggableSecurityTrimmerIsPrePhase;
	}

	internal LocationConfigurationCollection GetLocationConfigurationsInternal(bool refreshCache)
	{
		return Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache(this, refreshCache).LocationConfigurations;
	}

	internal void RemoveSearchConfigurationForTenant(Guid tenantId)
	{
		if (tenantId == Guid.Empty)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TenantMove_SearchConfig_EmptyTenant));
		}
		if (tenantId == SearchObjectOwner.DefaultTenantId)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TenantMove_SearchConfig_DefaultTenant));
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(this, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		try
		{
			QueryPipelineDatabase.RemoveQueryPipelineConfigurationForTenant(tenantId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2142790u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveQueryPipelineConfigurationForTenant--Exception: {0}", ex);
			throw;
		}
		try
		{
			SqlSession searchSettingsStoreSqlSession = SearchSettingsStoreSqlSession;
			UserPreferenceSerializeHelper.RemoveUserPreferencesForTenant(searchSettingsStoreSqlSession, tenantId);
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2142791u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveUserPreferencesForTenant--Exception: {0}", ex2);
			throw;
		}
		try
		{
			SearchObjectOwner owner = new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty);
			Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
			ranking.RemoveRelevanceSettingsForTenant(tenantId);
		}
		catch (Exception ex3)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209417u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveRankingSettingsForTenant--Exception: {0}", ex3);
			throw;
		}
		try
		{
			SearchObjectOwner owner2 = new SearchObjectOwner(Guid.Empty, Guid.Empty, tenantId, SearchObjectOwner.LocalSPFarmId);
			Ranking ranking2 = new Ranking(this, RankingFilter.Administration, owner2);
			ranking2.RemoveAllLanguagePhrasesForTenant();
		}
		catch (Exception ex4)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(8266904u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveLanguagePhrasesForTenant--Exception: {0}", ex4);
			throw;
		}
		try
		{
			Schema schema = new Schema(this, tenantId, Guid.Empty);
			schema.DeleteSchema();
		}
		catch (Exception ex5)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2371586u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveSchemaSettingsForTenant--Exception: {0}", ex5);
			throw;
		}
		try
		{
			foreach (LinksStore item in (IEnumerable<LinksStore>)LinksStores)
			{
				Microsoft.Office.Server.Search.Query.QueryLogProcessor.RemoveQueryLoggingForTenant(item, tenantId);
			}
		}
		catch (Exception ex6)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2392351u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveQueryLoggingForTenant--Exception: {0}", ex6);
			throw;
		}
		try
		{
			DeleteAnalyticsTenantSettings(tenantId);
			DeleteAllUsageDataForTenant(tenantId);
		}
		catch (Exception ex7)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2404490u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveAnalyticsSettingsAndDataForTenant--Exception: {0}", ex7);
			throw;
		}
		try
		{
			Microsoft.Office.Server.Search.Administration.SecurityRole securityRole = new Microsoft.Office.Server.Search.Administration.SecurityRole(this, tenantId, Microsoft.Office.Server.Search.Administration.SecurityRole.CrawlLogReadRole);
			securityRole.Delete();
		}
		catch (Exception ex8)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2393562u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveSchemaSettingsForTenant--Exception removing crawllogreadpermission: {0}", ex8);
			throw;
		}
	}

	internal static SPVssComponentDefinition CreateVSSComponentForDB(string logicalPath, string description, SPDatabase db)
	{
		Guid guid = new Guid("f8544ac1-0611-4fa5-b04b-f7ee00b03277");
		Guid guid2 = new Guid("a65faa63-5ea8-4ebc-9dbd-a0c4db26912a");
		string name = db.Name;
		string text = db.Server.Address;
		string dependencyPath = db.ServiceInstance.NormalizedDataSource;
		bool flag = false;
		try
		{
			Version version = new Version("9.00.000");
			SqlSession session = SqlSession.GetSession(db.DatabaseConnectionString);
			SqlCommand command = new SqlCommand("SELECT SERVERPROPERTY('ProductVersion'), SERVERPROPERTY('ServerName')");
			using SqlDataReader sqlDataReader = session.ExecuteReader(command);
			if (sqlDataReader.Read())
			{
				Version version2 = new Version(sqlDataReader.GetString(0));
				flag = version2 >= version;
				dependencyPath = sqlDataReader.GetString(1);
			}
		}
		catch (SqlException)
		{
		}
		try
		{
			ManagementScope scope = new ManagementScope("\\\\" + Environment.MachineName + "\\root\\Microsoft\\SqlServer\\ComputerManagement");
			ManagementClass managementClass = new ManagementClass(scope, new ManagementPath("SqlServerAlias"), null);
			managementClass.Get();
			foreach (ManagementObject instance in managementClass.GetInstances())
			{
				if (string.Compare((string)instance.GetPropertyValue("AliasName"), text, StringComparison.InvariantCultureIgnoreCase) == 0)
				{
					text = (string)instance.GetPropertyValue("ServerName");
					text = text.Split('\\')[0];
					break;
				}
			}
		}
		catch (ManagementException)
		{
		}
		Guid id = (flag ? guid2 : guid);
		return new SPVssComponentDefinition(id, text, logicalPath, name, description, dependencyPath);
	}

	private bool InitializeIsSupportedTopology(bool isTopologySupported)
	{
		isSupportedTopology = isTopologySupported;
		isSupportedTopologyInitialized = true;
		return isSupportedTopology;
	}

	private void ProcessSqlExceptionDuringRestore(SqlException sqlException)
	{
		if (sqlException.Number == 3906)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3547411u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Warning: Search Application {0}: Failed to update read-only SQL database: {1}", base.Name, sqlException.Message);
			return;
		}
		throw sqlException;
	}

	private void ProcessDatabaseExceptionDuringRestore(DatabaseException dbException)
	{
		if (dbException.SqlErrorNumber == 3906)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6697936u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Warning: Search Application {0}: Failed to update read-only SQL database: {1}", base.Name, dbException.Message);
			return;
		}
		throw dbException;
	}

	internal void UpdateAccessRulesForDatabases()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7156361u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Update permissions for databases", base.Name);
		foreach (SearchDatabase allSearchDatabase in AllSearchDatabases)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7156362u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: UpdatePermissions for {1}", base.Name, allSearchDatabase.Name);
			allSearchDatabase.UpdateAccessRules(this);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7156363u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Update permissions for databases finished", base.Name);
	}

	internal void SynchronizeDatabases()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747827u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Databases access rules synchronization", base.Name);
		if (SearchAdminDatabase != null)
		{
			SearchAdminDatabase.SynchronizeAccessRules(this);
			if (SearchSettingsDatabase != null)
			{
				try
				{
					SearchSettingsDatabase.SynchronizeAccessRules(this);
				}
				catch (SqlException sqlException)
				{
					ProcessSqlExceptionDuringRestore(sqlException);
				}
			}
			foreach (CrawlStore item in (IEnumerable<CrawlStore>)CrawlStores)
			{
				SearchDatabase database = item.Database;
				if (database != null)
				{
					try
					{
						database.SynchronizeAccessRules(this);
					}
					catch (SqlException sqlException2)
					{
						ProcessSqlExceptionDuringRestore(sqlException2);
					}
				}
			}
			foreach (AnalyticsReportingStore item2 in (IEnumerable<AnalyticsReportingStore>)AnalyticsReportingStores)
			{
				SearchDatabase database2 = item2.Database;
				if (database2 != null)
				{
					try
					{
						database2.SynchronizeAccessRules(this);
					}
					catch (SqlException sqlException3)
					{
						ProcessSqlExceptionDuringRestore(sqlException3);
					}
				}
			}
			foreach (LinksStore item3 in (IEnumerable<LinksStore>)LinksStores)
			{
				SearchDatabase database3 = item3.Database;
				if (database3 != null)
				{
					try
					{
						database3.SynchronizeAccessRules(this);
					}
					catch (SqlException sqlException4)
					{
						ProcessSqlExceptionDuringRestore(sqlException4);
					}
				}
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747828u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Databases access rules synchronization finished", base.Name);
	}

	internal void InitDefaultTopology(SearchServiceInstance instance)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747829u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Search Application {0}: Creating Default topology", base.Name);
		if (AdminComponent.DesiredServer == null)
		{
			AdminComponent.RequestMove(instance, instance.DefaultIndexLocation);
		}
		CrawlComponents.ForceRefresh();
		if (CrawlComponents.Count > 0)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ActiveCrawlTopologyAlreadyExists));
		}
		CrawlStore crawlStore = null;
		using (IEnumerator<CrawlStore> enumerator = ((IEnumerable<CrawlStore>)CrawlStores).GetEnumerator())
		{
			if (enumerator.MoveNext())
			{
				CrawlStore current = enumerator.Current;
				crawlStore = current;
			}
		}
		if (crawlStore == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoCrawlStore));
		}
		LinksStore linksStore = null;
		using (IEnumerator<LinksStore> enumerator2 = ((IEnumerable<LinksStore>)LinksStores).GetEnumerator())
		{
			if (enumerator2.MoveNext())
			{
				LinksStore current2 = enumerator2.Current;
				linksStore = current2;
			}
		}
		if (linksStore == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoLinksStore));
		}
		AnalyticsReportingStore analyticsReportingStore = null;
		using (IEnumerator<AnalyticsReportingStore> enumerator3 = ((IEnumerable<AnalyticsReportingStore>)AnalyticsReportingStores).GetEnumerator())
		{
			if (enumerator3.MoveNext())
			{
				AnalyticsReportingStore current3 = enumerator3.Current;
				analyticsReportingStore = current3;
			}
		}
		if (analyticsReportingStore == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoAnalyticsReportingStore));
		}
		try
		{
			ActivateDefaultSearchTopology(instance.Server.Name);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594826u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Search Application {0}: Failed to activate topology - {1}", base.Name, ex);
		}
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.StartSearchQueryAndSiteSettingsServiceInstance(instance.Server.Name);
	}

	private void UpdatePartitionIdManagedProperty(bool enabled)
	{
		Schema schema = new Schema(this);
		ManagedProperty managedProperty = schema.AllManagedProperties["HostingPartition"];
		managedProperty.Retrievable = enabled;
		managedProperty.EnabledForScoping = enabled;
		managedProperty.Update();
	}

	private void LoadPartitionOptionsFromAdminDB()
	{
		Schema schema = new Schema(this);
		ManagedProperty managedProperty = schema.AllManagedProperties["HostingPartition"];
		SPPartitionOptions sPPartitionOptions = (managedProperty.Retrievable ? SPPartitionOptions.UniquePartitionPerSubscription : SPPartitionOptions.UnPartitioned);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1360665u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "LoadPartitionOptionsFromAdminDB, setting the value to {0}", sPPartitionOptions.ToString());
		SPServiceApplicationUtilities.SetPartitionOptions(this, sPPartitionOptions);
		Update();
	}

	internal void CreateLinkListForApplication()
	{
		Guid id = base.Id;
		string name = base.Name;
		string text = id.ToString();
		text = "SSA" + text.Replace("-", "").Replace("{", "").Replace("}", "");
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1714841463u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CreateLinkListForApplication:Creating Link List for SSA {1} - key:{0}.", text, name);
		try
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			if (local == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1714841464u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Administration web application doesn't exist.");
				return;
			}
			using SPSite sPSite = local.Sites["/"];
			if (sPSite == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1714841465u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "The central admin site does not exist.");
				return;
			}
			SPWeb rootWeb = sPSite.RootWeb;
			if (rootWeb == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295545u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "The central admin web does not exist.");
				return;
			}
			SPList sPList = null;
			if (rootWeb.Properties.ContainsKey(text))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295585u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "ProvisionLinksForYouList: found Links list for this Search Service Application by key.");
				string g = rootWeb.Properties["SSA"];
				try
				{
					Guid uniqueID = new Guid(g);
					sPList = rootWeb.Lists[uniqueID];
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295586u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "ProvisionLinksForYouList: get Links list for this Search Service Application by key.");
				}
				catch (SPException)
				{
				}
				catch (ArgumentException)
				{
				}
				catch (FormatException)
				{
				}
				catch (OverflowException)
				{
				}
			}
			if (sPList == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295587u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CreateLinkListForApplication: create new Links list for Search Service Application - {0}. ", "SSA");
				Guid uniqueID2 = rootWeb.Lists.Add(text, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2Admin_LinksForYouListDescription), SPListTemplateType.Links);
				sPList = rootWeb.Lists[uniqueID2];
				if (sPList == null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295588u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CreateLinkListForApplication: Links list for Search Service Application doesn't exist - {0}.", "SSA");
				}
				else
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295589u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CreateLinkListForApplication: verified Links list for Search Service Application exist- {0}", "SSA");
				}
			}
		}
		catch (Exception ex5)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295590u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication.CreateLinkListForApplication - can't access the central admin site: {0}", ex5);
		}
	}

	internal void ShortcutsSites(out string searchCenterUrl, out string centralAdminUrl)
	{
		centralAdminUrl = string.Empty;
		searchCenterUrl = string.Empty;
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMSSSKU() && !Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMSSExpressSKU())
		{
			return;
		}
		try
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			if (local == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295591u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Administration web application doesn't exist.");
			}
			else
			{
				using SPSite sPSite = local.Sites["/"];
				if (sPSite == null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295592u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "The central admin site does not exist.");
				}
				else if (sPSite.RootWeb != null)
				{
					centralAdminUrl = sPSite.RootWeb.Url;
				}
				else
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295593u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "The central admin site RootWeb does not exist.");
				}
			}
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295594u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication.ShortcutsSites - can't access the central admin site", ex);
		}
		foreach (SPWebApplication webApplication in SPWebService.ContentService.WebApplications)
		{
			foreach (SPSite site in webApplication.Sites)
			{
				if (!site.RootWeb.WebTemplate.Equals("SRCHCEN", StringComparison.OrdinalIgnoreCase) && !site.RootWeb.WebTemplate.Equals("SRCHCENTERLITE", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				SPServiceContext context = SPServiceContext.GetContext(site);
				if (context != null)
				{
					SPServiceApplicationProxy defaultProxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
					if (defaultProxy != null)
					{
						SearchServiceApplicationProxy searchServiceApplicationProxy = defaultProxy as SearchServiceApplicationProxy;
						if (searchServiceApplicationProxy != null)
						{
							if (IsConnected(searchServiceApplicationProxy))
							{
								searchCenterUrl = site.RootWeb.Url;
								return;
							}
						}
						else
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295595u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Incorrect type of proxy.", site.RootWeb.Url);
						}
					}
					else
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295596u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Can't get default proxy for site {0}.", site.RootWeb.Url);
					}
				}
				else
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1731295597u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Can't get setrvice context for site {0}.", site.RootWeb.Url);
				}
			}
		}
	}

	private void SynchronizeDefaultContentSources()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1701209652u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "search application {0}: synchronizing default content sources", base.Name);
		if (NeedsReset)
		{
			Reset(disableAlerts: true);
		}
		SearchServiceInstance local = SearchServiceInstance.Local;
		Microsoft.Office.Server.Search.Administration.GathererApplication gathererApplication = new Microsoft.Office.Server.Search.Administration.OSSIndexGathererApplication(local, this, AdminComponent.IndexLocation, CloudIndex);
		gathererApplication.PrimaryGathererProject.ProvisionContentSources();
		if (NeedsResume)
		{
			SearchApi.SetRequestToResumeSearchApplication(2, canWait: true);
			NeedsResume = false;
			Update();
		}
		Microsoft.Office.Server.Search.Administration.UrlFixup.FixUp(base.Farm, this);
	}

	private void SetBackupCleanupStatus(BackupCleanupStatus status)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209418u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Updating 'backupCleanupStatus' (Current - '{0}', New - '{1}') for '{2}'", backupCleanupStatus, status, base.Name);
		int num = 4;
		while (true)
		{
			try
			{
				if (num == 4)
				{
					backupCleanupStatus = status;
					Update();
					break;
				}
				SearchServiceApplication searchServiceApplication = Clone() as SearchServiceApplication;
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209419u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Retry (attempt - {0}) updating 'backupCleanupStatus' (Current - '{1}', New - '{2}') for '{3}'.", (4 - num).ToString(), searchServiceApplication.backupCleanupStatus, status, base.Name);
				searchServiceApplication.backupCleanupStatus = status;
				searchServiceApplication.Update();
				break;
			}
			catch (SPUpdatedConcurrencyException ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209420u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to update 'backupCleanupStatus' for '{0}'. {1}", base.Name, ex.ToString());
				num--;
				if (num == 0)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209421u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Maximum retry count exceeded. Throw SPUpdatedConcurrencyException.");
					throw;
				}
			}
		}
	}

	private void BackupCleanupRequestToResumeIndexController(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level)
	{
		if (IsIndexControllerPaused(level, 2))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209422u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Index controller for '{0}' has been paused (Level = {1}, Reason = {2}).", base.Name, level, 2);
			for (int num = 5; num > 0; num--)
			{
				if (SetRequestToResumeIndexController(level, 2))
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209423u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Completed index controller resume request (Level = {0}, Reason = {1}) for '{2}'.", level, 2, base.Name);
					BackupCleanupStatus backupCleanupStatus = ((level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS) ? BackupCleanupStatus.IndexControllerCrawlsResumeRequested : BackupCleanupStatus.IndexControllerMasterMergeResumeRequested);
					SetBackupCleanupStatus(backupCleanupStatus);
					break;
				}
				Thread.Sleep(1000);
			}
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209424u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Index controller for '{0}' is still resuming or already resumed.(Level = {1}, Reason = {2}).", base.Name, level, 2);
			BackupCleanupStatus backupCleanupStatus2 = ((level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS) ? BackupCleanupStatus.IndexControllerCrawlsResumeRequested : BackupCleanupStatus.IndexControllerMasterMergeResumeRequested);
			SetBackupCleanupStatus(backupCleanupStatus2);
		}
	}

	private void BackupCleanupRequestToResumeCrawls()
	{
		if ((IsPaused() & 2) != 0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209425u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : '{0}' is paused (Level = {1}, Reason = {2}).", base.Name, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, 2);
			for (int num = 5; num > 0; num--)
			{
				if (SearchApi.SetRequestToResumeSearchApplication(2, canWait: false))
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209426u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Completed crawler resume request (Level = {0}, Reason = {1}) for '{2}'.", Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, 2, base.Name);
					SetBackupCleanupStatus(BackupCleanupStatus.CrawlsAndFeedingResumeRequested);
					break;
				}
				Thread.Sleep(1000);
			}
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209427u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : '{0}' is still resuming or already resumed (Level = {1}, Reason = {2}).", base.Name, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, 2);
			SetBackupCleanupStatus(BackupCleanupStatus.CrawlsAndFeedingResumeRequested);
		}
	}

	private void ResumeManagementAgentInBackupCleanup()
	{
		if (IsPaused() != 2)
		{
			SetBackupCleanupStatus(BackupCleanupStatus.ManagementAgentsResumed);
			return;
		}
		SystemClient systemClient = GetSystemClient();
		int num = 0;
		List<string> list = new List<string>();
		list.Add("AnalysisEngineComponent");
		list.Add("ContentTransformation/ContentEngine");
		list.Add("InteractionEngine");
		List<string> list2 = list;
		try
		{
			foreach (string item in list2)
			{
				try
				{
					IPauseResumeManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<IPauseResumeManagementAgent>(systemClient.NodeName, item);
					if (managementAgentClient.IsPaused())
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209428u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Resuming management agent '{0}' for '{1}'.", item, base.Name);
						managementAgentClient.Resume();
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209429u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Resumed management agent '{0}' for '{1}'.", item, base.Name);
					}
					else
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209430u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Management agent '{0}' for '{1}' is already resumed.", item, base.Name);
					}
					num++;
				}
				catch (ThreadAbortException)
				{
				}
				catch (OutOfMemoryException)
				{
					throw;
				}
				catch (Exception ex3)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209431u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Failed to resume management agent '{0}' for '{1}'.: {2}", item, base.Name, ex3);
					break;
				}
			}
		}
		finally
		{
			systemClient.Disconnect();
		}
		if (num == EnumerableHelper.Count(list2))
		{
			SetBackupCleanupStatus(BackupCleanupStatus.ManagementAgentsResumed);
		}
	}

	private void UpdateBackupCleanupStatusIfIndexControllerResumed(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level)
	{
		if (IsIndexControllerResumed(level, 2))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209432u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Index controller for '{2}' is resumed (Level = {0}, Reason = {1}).", level, 2, base.Name);
			BackupCleanupStatus backupCleanupStatus = ((level == Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS) ? BackupCleanupStatus.IndexControllerCrawlsResumed : BackupCleanupStatus.IndexControllerMasterMergeResumed);
			SetBackupCleanupStatus(backupCleanupStatus);
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209433u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Waiting until index controller for '{2}' completes resuming (Level = {0}, Reason = {1}).", level, 2, base.Name);
		}
	}

	private void UpdateBackupCleanupStatusIfSSAResumedCrawls()
	{
		if (searchApi.IsSearchApplicationResumed(2))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209434u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : '{0}' is resumed (Level = {1}, Reason = {2}).", base.Name, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, 2);
			SetBackupCleanupStatus(BackupCleanupStatus.CrawlsAndFeedingResumed);
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209435u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Waiting until '{0}' completes resuming (Level = {1}, Reason = {2}).", base.Name, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS, 2);
		}
	}

	private void RunBackupCleanupTask()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209436u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Running cleanup task for '{0}'.", base.Name);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209437u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Current status '{0}'.", backupCleanupStatus.ToString());
		if ((IsPaused() & 2) != 0)
		{
			if (backupCleanupStatus == BackupCleanupStatus.None)
			{
				BackupCleanupRequestToResumeIndexController(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS);
			}
			if (backupCleanupStatus == BackupCleanupStatus.IndexControllerCrawlsResumeRequested)
			{
				UpdateBackupCleanupStatusIfIndexControllerResumed(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_CRAWLS);
			}
			if (backupCleanupStatus == BackupCleanupStatus.IndexControllerCrawlsResumed)
			{
				ResumeManagementAgentInBackupCleanup();
			}
			if (backupCleanupStatus == BackupCleanupStatus.ManagementAgentsResumed)
			{
				BackupCleanupRequestToResumeCrawls();
			}
			return;
		}
		if (backupCleanupStatus != BackupCleanupStatus.IndexControllerMasterMergeResumeRequested && backupCleanupStatus != BackupCleanupStatus.IndexControllerMasterMergeResumed && backupCleanupStatus != BackupCleanupStatus.CrawlsAndFeedingResumed)
		{
			UpdateBackupCleanupStatusIfSSAResumedCrawls();
		}
		if (backupCleanupStatus == BackupCleanupStatus.CrawlsAndFeedingResumed)
		{
			BackupCleanupRequestToResumeIndexController(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE);
		}
		if (backupCleanupStatus == BackupCleanupStatus.IndexControllerMasterMergeResumeRequested)
		{
			UpdateBackupCleanupStatusIfIndexControllerResumed(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE);
		}
		if (backupCleanupStatus == BackupCleanupStatus.IndexControllerMasterMergeResumed)
		{
			ResetBackupRestoreStates(BackupRestoreStatus.None, Microsoft.Office.Server.Search.Administration.SearchApplicationState.Backup);
			SetBackupCleanupStatus(BackupCleanupStatus.None);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2209438u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Backup Cleanup Task : Completed cleanup task for '{0}'.", base.Name);
		}
	}

	private static void LogCorrelationId()
	{
		Guid guid = Microsoft.Office.Server.Diagnostics.ULS.CorrelationGet();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718378803u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::Execute--Correlation Id: {0}", guid.ToString());
	}

	internal Guid GetPartitionId(Guid rawPartitionId)
	{
		return SPServiceApplicationUtilities.ResolvePartitionId(this, rawPartitionId);
	}

	private void LoadConfigSettingsFromAdminDB()
	{
		if (IsAdminDBOnline)
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "alertsEnabled", ref alertsEnabled);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "alertNotificationQuota", ref alertNotificationQuota);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "alertNotificationFormat", ref alertNotificationFormat);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "alertNotificationFormatVersion", ref alertNotificationFormatVersion);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "indexLocation", ref indexLocation);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "hitHighLightingEnabled", ref hitHighLightingEnabled);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "querySuggestionsEnabled", ref querySuggestionsEnabled);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "personalQuerySuggestionsEnabled", ref personalQuerySuggestionsEnabled);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "searchCenterUrl", ref searchCenterUrl);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "sharedSearchBoxSettings", ref searchCenterUrl);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "headQueryFrequencyThreshold", ref headQueryFrequencyThreshold);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "verboseQueryMonitoring", ref verboseQueryMonitoring);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "minutesBeforeAbandoningQueryComponent", ref minutesBeforeAbandoningQueryComponent);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "minimumReadyQueryComponentsPerPartition", ref minimumReadyQueryComponentsPerPartition);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerPropertyList(this, "qp_PluggableSecurityTrimmerIds", ref qp_PluggableSecurityTrimmerIds);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "qp_PluggableSecurityTrimmerTypeNames", ref qp_PluggableSecurityTrimmerTypeNames);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "qp_PluggableSecurityTrimmerProperties", ref qp_PluggableSecurityTrimmerProperties);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolPropertyList(this, "qp_PluggableSecurityTrimmerIsPrePhase", ref qp_PluggableSecurityTrimmerIsPrePhase);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "nextDatabaseCleanup", ref nextDatabaseCleanup);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "diacriticSensitive", ref diacriticSensitive);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "automaticallyCreatedStartAddresses", ref automaticallyCreatedStartAddresses);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "queryAccessList", ref queryAccessList);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetGuidPropertyList(this, "farmIdsForAlerts", ref farmIdsForAlerts);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "nameNormalizationEnabled", ref nameNormalizationEnabled);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "nameNormalizationPreferredNamePID", ref nameNormalizationPreferredNamePID);
			int intVal = 0;
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "defaultSearchProvider", ref intVal))
			{
				defaultSearchProvider = (Microsoft.Office.Server.Search.Query.SearchProvider)intVal;
			}
			List<byte> byteList = new List<byte>();
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBytePropertyList(this, "tripleDESKey", ref byteList);
			if (byteList.Count != 0)
			{
				tripleDESKey = byteList.ToArray();
			}
			else
			{
				tripleDESKey = null;
			}
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "latencyBasedQueryThrottling", ref latencyBasedQueryThrottling);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "cpuBasedQueryThrottling", ref latencyBasedQueryThrottling);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "loadBasedQueryThrottling", ref latencyBasedQueryThrottling);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "useSimpleSchemaUI", ref useSimpleSchemaUI);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "DefaultQueryTimeout", ref defaultQueryTimeout);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "MaxQueryTimeout", ref maxQueryTimeout);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "MinimumPartialQueryTimeout", ref minimumPartialQueryTimeout);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "MaxKeywordQueryTextLength", ref maxKeywordQueryTextLength);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "DiscoveryMaxKeywordQueryTextLength", ref discoveryMaxKeywordQueryTextLength);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "DiscoveryMaxRowLimit", ref discoveryMaxRowLimit);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "MaxRowLimit", ref maxRowLimit);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "MaxRankingModels", ref maxRankingModels);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetSPEncryptedStringProperty(this, "aesEncryptionKey", ref aesEncryptionKey);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "AllowQueryDebugMode", ref allowQueryDebugMode);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "AllowPartialResults", ref allowPartialResults);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "DisablePreviewMetadataSubmission", ref disablePreviewMetadataSubmission);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "cloudIndex", ref cloudIndex);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "UseSearchSettingDbForLanguageResources", ref useSearchSettingDbForLanguageResources);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "cp_ContentProcessingEnrichmentServiceEndpoint", ref cp_ContentProcessingEnrichmentServiceEndpoint);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringProperty(this, "cp_ContentProcessingEnrichmentServiceTrigger", ref cp_ContentProcessingEnrichmentServiceTrigger);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceTimeout", ref cp_ContentProcessingEnrichmentServiceTimeout);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceMaxFieldSize", ref cp_ContentProcessingEnrichmentServiceMaxFieldSize);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceMaxRecordSize", ref cp_ContentProcessingEnrichmentServiceMaxRecordSize);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "cp_ContentProcessingEnrichmentServiceHiddenFields", ref cp_ContentProcessingEnrichmentServiceHiddenFields);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "cp_ContentProcessingEnrichmentServiceReadOnlyFields", ref cp_ContentProcessingEnrichmentServiceReadOnlyFields);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "cp_ContentProcessingEnrichmentServiceInputFields", ref cp_ContentProcessingEnrichmentServiceInputFields);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetStringPropertyList(this, "cp_ContentProcessingEnrichmentServiceOutputFields", ref cp_ContentProcessingEnrichmentServiceOutputFields);
			int intVal2 = 0;
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceFailureMode", ref intVal2);
			cp_ContentProcessingEnrichmentServiceFailureMode = (FailureMode)intVal2;
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "cp_ContentProcessingEnrichmentServiceDebugMode", ref cp_ContentProcessingEnrichmentServiceDebugMode);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetBoolProperty(this, "cp_ContentProcessingEnrichmentServiceSendRawData", ref cp_ContentProcessingEnrichmentServiceSendRawData);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.TryGetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceMaxRawDataSize", ref cp_ContentProcessingEnrichmentServiceMaxRawDataSize);
			base.Update();
		}
	}

	internal void StoreConfigurationSettingsInAdminDB(bool checkPerPropertyFlag)
	{
		if (IsAdminDBOnline)
		{
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AlertsEnabled))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "alertsEnabled", alertsEnabled);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AlertsEnabled);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AlertNotificationQuota))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "alertNotificationQuota", alertNotificationQuota);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AlertNotificationQuota);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AlertNotificationFormat))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "alertNotificationFormat", alertNotificationFormat);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AlertNotificationFormat);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AlertNotificationFormatVersion))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "alertNotificationFormatVersion", alertNotificationFormatVersion);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AlertNotificationFormatVersion);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.IndexLocation))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "indexLocation", indexLocation);
				dirtyConfigProperties.Remove(BackupRestoreProperties.IndexLocation);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.EnableHitHighlighting))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "hitHighLightingEnabled", hitHighLightingEnabled);
				dirtyConfigProperties.Remove(BackupRestoreProperties.EnableHitHighlighting);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.QuerySuggestionsEnabled))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "querySuggestionsEnabled", querySuggestionsEnabled);
				dirtyConfigProperties.Remove(BackupRestoreProperties.QuerySuggestionsEnabled);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.PersonalQuerySuggestionsEnabled))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "personalQuerySuggestionsEnabled", personalQuerySuggestionsEnabled);
				dirtyConfigProperties.Remove(BackupRestoreProperties.PersonalQuerySuggestionsEnabled);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.SearchCenterUrl))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "searchCenterUrl", searchCenterUrl);
				dirtyConfigProperties.Remove(BackupRestoreProperties.SearchCenterUrl);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.SharedSearchBoxSettings))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "sharedSearchBoxSettings", sharedSearchBoxSettings);
				dirtyConfigProperties.Remove(BackupRestoreProperties.SharedSearchBoxSettings);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.HeadQueryFrequencyThreshold))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "headQueryFrequencyThreshold", headQueryFrequencyThreshold);
				dirtyConfigProperties.Remove(BackupRestoreProperties.HeadQueryFrequencyThreshold);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.VerboseQueryMonitoring))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "verboseQueryMonitoring", verboseQueryMonitoring);
				dirtyConfigProperties.Remove(BackupRestoreProperties.VerboseQueryMonitoring);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MinutesBeforeAbandoningQueryComponent))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "minutesBeforeAbandoningQueryComponent", minutesBeforeAbandoningQueryComponent);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MinutesBeforeAbandoningQueryComponent);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MinutesBeforeAbandoningQueryComponent))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "minimumReadyQueryComponentsPerPartition", minimumReadyQueryComponentsPerPartition);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MinutesBeforeAbandoningQueryComponent);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.NextDatabaseCleanup))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "nextDatabaseCleanup", nextDatabaseCleanup);
				dirtyConfigProperties.Remove(BackupRestoreProperties.NextDatabaseCleanup);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.DiacriticSensitive))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "diacriticSensitive", diacriticSensitive);
				dirtyConfigProperties.Remove(BackupRestoreProperties.DiacriticSensitive);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(qp_PluggableSecurityTrimmerIds, shadow_qp_PluggableSecurityTrimmerIds))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "qp_PluggableSecurityTrimmerIds", qp_PluggableSecurityTrimmerIds);
				CopyList(qp_PluggableSecurityTrimmerIds, ref shadow_qp_PluggableSecurityTrimmerIds);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(qp_PluggableSecurityTrimmerTypeNames, shadow_qp_PluggableSecurityTrimmerTypeNames))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "qp_PluggableSecurityTrimmerTypeNames", qp_PluggableSecurityTrimmerTypeNames);
				CopyList(qp_PluggableSecurityTrimmerTypeNames, ref shadow_qp_PluggableSecurityTrimmerTypeNames);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(qp_PluggableSecurityTrimmerProperties, shadow_qp_PluggableSecurityTrimmerProperties))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "qp_PluggableSecurityTrimmerProperties", qp_PluggableSecurityTrimmerProperties);
				CopyList(qp_PluggableSecurityTrimmerProperties, ref shadow_qp_PluggableSecurityTrimmerProperties);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(qp_PluggableSecurityTrimmerIsPrePhase, shadow_qp_PluggableSecurityTrimmerIsPrePhase))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "qp_PluggableSecurityTrimmerIsPrePhase", qp_PluggableSecurityTrimmerIsPrePhase);
				CopyList(qp_PluggableSecurityTrimmerIsPrePhase, ref shadow_qp_PluggableSecurityTrimmerIsPrePhase);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(automaticallyCreatedStartAddresses, shadow_AutomaticallyCreatedStartAddresses))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "automaticallyCreatedStartAddresses", automaticallyCreatedStartAddresses);
				CopyList(automaticallyCreatedStartAddresses, ref shadow_AutomaticallyCreatedStartAddresses);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(queryAccessList, shadow_QueryAccessList))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "queryAccessList", queryAccessList);
				CopyList(queryAccessList, ref shadow_QueryAccessList);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.TripleDESKey))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyArray(this, "tripleDESKey", TripleDESKey);
				dirtyConfigProperties.Remove(BackupRestoreProperties.TripleDESKey);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AesEncryptionKey))
			{
				byte[] aESEncryptionKeyByteArray = GetAESEncryptionKeyByteArray(aesEncryptionKey);
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyArray(this, "aesEncryptionKey", aESEncryptionKeyByteArray);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AesEncryptionKey);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.DefaultSearchProvider))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "defaultSearchProvider", (int)defaultSearchProvider);
				dirtyConfigProperties.Remove(BackupRestoreProperties.DefaultSearchProvider);
			}
			if (!checkPerPropertyFlag || !SequentiallyCompareList(farmIdsForAlerts, shadow_FarmIdsForAlerts))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "farmIdsForAlerts", farmIdsForAlerts);
				CopyList(farmIdsForAlerts, ref shadow_FarmIdsForAlerts);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.NameNormalizationEnabled))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "nameNormalizationEnabled", nameNormalizationEnabled);
				dirtyConfigProperties.Remove(BackupRestoreProperties.NameNormalizationEnabled);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.NameNormalizationPreferredNamePID))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "nameNormalizationPreferredNamePID", nameNormalizationPreferredNamePID);
				dirtyConfigProperties.Remove(BackupRestoreProperties.NameNormalizationPreferredNamePID);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.LatencyBasedQueryThrottling))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "latencyBasedQueryThrottling", latencyBasedQueryThrottling);
				dirtyConfigProperties.Remove(BackupRestoreProperties.LatencyBasedQueryThrottling);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.CpuBasedQueryThrottling))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "cpuBasedQueryThrottling", cpuBasedQueryThrottling);
				dirtyConfigProperties.Remove(BackupRestoreProperties.LatencyBasedQueryThrottling);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.LoadBasedQueryThrottling))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "loadBasedQueryThrottling", loadBasedQueryThrottling);
				dirtyConfigProperties.Remove(BackupRestoreProperties.LoadBasedQueryThrottling);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.CloudIndex))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "cloudIndex", cloudIndex);
				dirtyConfigProperties.Remove(BackupRestoreProperties.CloudIndex);
			}
			if ((!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.QscProperties)) && SaveQscProperties())
			{
				dirtyConfigProperties.Remove(BackupRestoreProperties.QscProperties);
			}
			if ((!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.LingComponentsStatusProperties)) && SaveLingComponentsStatusProperties())
			{
				dirtyConfigProperties.Remove(BackupRestoreProperties.LingComponentsStatusProperties);
			}
			if ((!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.RecommendationsProperties)) && SaveRecommendationsProperties())
			{
				dirtyConfigProperties.Remove(BackupRestoreProperties.RecommendationsProperties);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.UseSimpleSchemaUI))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "useSimpleSchemaUI", useSimpleSchemaUI);
				dirtyConfigProperties.Remove(BackupRestoreProperties.UseSimpleSchemaUI);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.DefaultQueryTimeout))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "DefaultQueryTimeout", defaultQueryTimeout);
				dirtyConfigProperties.Remove(BackupRestoreProperties.DefaultQueryTimeout);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MaxQueryTimeout))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "MaxQueryTimeout", maxQueryTimeout);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MaxQueryTimeout);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MinimumPartialQueryTimeout))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "MinimumPartialQueryTimeout", minimumPartialQueryTimeout);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MinimumPartialQueryTimeout);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MaxKeywordQueryTextLength))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "MaxKeywordQueryTextLength", maxKeywordQueryTextLength);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MaxKeywordQueryTextLength);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.DiscoveryMaxKeywordQueryTextLength))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "DiscoveryMaxKeywordQueryTextLength", discoveryMaxKeywordQueryTextLength);
				dirtyConfigProperties.Remove(BackupRestoreProperties.DiscoveryMaxKeywordQueryTextLength);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.DiscoveryMaxRowLimit))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "DiscoveryMaxRowLimit", discoveryMaxRowLimit);
				dirtyConfigProperties.Remove(BackupRestoreProperties.DiscoveryMaxRowLimit);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MaxRowLimit))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "MaxRowLimit", maxRowLimit);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MaxRowLimit);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.MaxRankingModels))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "MaxRankingModels", maxRankingModels);
				dirtyConfigProperties.Remove(BackupRestoreProperties.MaxRankingModels);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AllowQueryDebugMode))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "AllowQueryDebugMode", allowQueryDebugMode);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AllowQueryDebugMode);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.AllowPartialResults))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "AllowPartialResults", allowPartialResults);
				dirtyConfigProperties.Remove(BackupRestoreProperties.AllowPartialResults);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.DisablePreviewMetadataSubmission))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "DisablePreviewMetadataSubmission", disablePreviewMetadataSubmission);
				dirtyConfigProperties.Remove(BackupRestoreProperties.DisablePreviewMetadataSubmission);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.SearchContentServiceEndpoint))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "SearchContentServiceEndpoint", searchContentServiceEndpoint);
				dirtyConfigProperties.Remove(BackupRestoreProperties.SearchContentServiceEndpoint);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.SharedServiceMonitoringEnabled))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "SharedServiceMonitoringEnabled", sharedServiceMonitoringEnabled);
				dirtyConfigProperties.Remove(BackupRestoreProperties.SharedServiceMonitoringEnabled);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.SharedServiceMonitoringInterval))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "SharedServiceMonitoringInterval", sharedServiceMonitoringInterval);
				dirtyConfigProperties.Remove(BackupRestoreProperties.SharedServiceMonitoringInterval);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.SharedServiceMonitoringTenant))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetGuidProperty(this, "SharedServiceMonitoringTenant", sharedServiceMonitoringTenant);
				dirtyConfigProperties.Remove(BackupRestoreProperties.SharedServiceMonitoringTenant);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.UseSearchSettingDbForLanguageResources))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "UseSearchSettingDbForLanguageResources", useSearchSettingDbForLanguageResources);
				dirtyConfigProperties.Remove(BackupRestoreProperties.UseSearchSettingDbForLanguageResources);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceEndpoint))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "cp_ContentProcessingEnrichmentServiceEndpoint", cp_ContentProcessingEnrichmentServiceEndpoint);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceEndpoint);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceFailureMode))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceFailureMode", (int)cp_ContentProcessingEnrichmentServiceFailureMode);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceFailureMode);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceHiddenFields))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "cp_ContentProcessingEnrichmentServiceHiddenFields", cp_ContentProcessingEnrichmentServiceHiddenFields);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceHiddenFields);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceInputFields))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "cp_ContentProcessingEnrichmentServiceInputFields", cp_ContentProcessingEnrichmentServiceInputFields);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceInputFields);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxFieldSize))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceMaxFieldSize", cp_ContentProcessingEnrichmentServiceMaxFieldSize);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxFieldSize);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxRecordSize))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceMaxRecordSize", cp_ContentProcessingEnrichmentServiceMaxRecordSize);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxRecordSize);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceOutputFields))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "cp_ContentProcessingEnrichmentServiceOutputFields", cp_ContentProcessingEnrichmentServiceOutputFields);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceOutputFields);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceReadOnlyFields))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetPropertyList(this, "cp_ContentProcessingEnrichmentServiceReadOnlyFields", cp_ContentProcessingEnrichmentServiceReadOnlyFields);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceReadOnlyFields);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceTimeout))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceTimeout", cp_ContentProcessingEnrichmentServiceTimeout);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceTimeout);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceTrigger))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetStringProperty(this, "cp_ContentProcessingEnrichmentServiceTrigger", cp_ContentProcessingEnrichmentServiceTrigger);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceTrigger);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceDebugMode))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "cp_ContentProcessingEnrichmentServiceDebugMode", cp_ContentProcessingEnrichmentServiceDebugMode);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceDebugMode);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceSendRawData))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetBoolProperty(this, "cp_ContentProcessingEnrichmentServiceSendRawData", cp_ContentProcessingEnrichmentServiceSendRawData);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceSendRawData);
			}
			if (!checkPerPropertyFlag || dirtyConfigProperties.Contains(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxRawDataSize))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SetIntegerProperty(this, "cp_ContentProcessingEnrichmentServiceMaxRawDataSize", cp_ContentProcessingEnrichmentServiceMaxRawDataSize);
				dirtyConfigProperties.Remove(BackupRestoreProperties.ContentProcessingEnrichmentServiceMaxRawDataSize);
			}
		}
	}

	internal void InitSearchAnalyticsPartitionInfo()
	{
		SearchAnalyticsSettings.InitPartitions();
	}

	public string GetSearchTerms(KeywordQueryProperties properties)
	{
		try
		{
			LogCorrelationId();
			_ImsQueryInternalType imsQueryInternalType = CreateIMSQueryInternal();
			return imsQueryInternalType.GetSearchTerms(properties);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747830u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSearchTerms--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public IDictionary<string, string> GetServiceProperties()
	{
		return new Dictionary<string, string>();
	}

	public ResultTableCollection Execute(QueryProperties properties)
	{
		try
		{
			LogCorrelationId();
			_ImsQueryInternalType imsQueryInternalType = CreateIMSQueryInternal();
			return imsQueryInternalType.Execute(properties, base.Id);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747832u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::Execute--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public PropertyInformation[] GetProperties(QueryProperties properties)
	{
		try
		{
			LogCorrelationId();
			ISearchQueryServiceApplication searchQueryServiceApplication = CreateQueryInternal(properties);
			return searchQueryServiceApplication.GetProperties(properties);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747833u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public ScopeInformation[] GetScopes(QueryProperties properties)
	{
		try
		{
			if (properties == null)
			{
				return null;
			}
			LogCorrelationId();
			Microsoft.Office.Server.Search.Query.SearchProvider resultsProvider = properties.ResultsProvider;
			properties.ResultsProvider = Microsoft.Office.Server.Search.Query.SearchProvider.SharepointSearch;
			ISearchQueryServiceApplication searchQueryServiceApplication = CreateQueryInternal(properties);
			properties.ResultsProvider = resultsProvider;
			return searchQueryServiceApplication.GetScopes(properties);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747873u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopes--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public StringCollection GetQuerySuggestions(QueryProperties properties, int iNumberOfSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters)
	{
		try
		{
			QuerySuggestionResults querySuggestionsWithResults = GetQuerySuggestionsWithResults(properties, iNumberOfSuggestions, 0, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms: false);
			if (querySuggestionsWithResults == null)
			{
				return null;
			}
			StringCollection stringCollection = new StringCollection();
			QuerySuggestionQuery[] queries = querySuggestionsWithResults.Queries;
			foreach (QuerySuggestionQuery querySuggestionQuery in queries)
			{
				stringCollection.Add(querySuggestionQuery.Query);
			}
			return stringCollection;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199697u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetQuerySuggestions--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public QuerySuggestionResults GetQuerySuggestionsWithResults(QueryProperties properties, int iNumberOfQuerySuggestions, int iNumberOfResultSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters, bool fPrefixMatchAllTerms)
	{
		try
		{
			if (properties == null)
			{
				return null;
			}
			LogCorrelationId();
			_ImsQueryInternalType imsQueryInternalType = CreateIMSQueryInternal();
			return imsQueryInternalType.GetQuerySuggestionsWithResults(properties, iNumberOfQuerySuggestions, iNumberOfResultSuggestions, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678427u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetQuerySuggestionsWithResults--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public QueryAutoCompletionResults GetQueryCompletions(QueryProperties properties, int numberOfCompletions, string sources, int cursorPosition)
	{
		try
		{
			if (properties == null)
			{
				return null;
			}
			LogCorrelationId();
			_ImsQueryInternalType imsQueryInternalType = CreateIMSQueryInternal();
			return imsQueryInternalType.GetQueryCompletions(properties, numberOfCompletions, sources, cursorPosition);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747874u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetQueryCompletions--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public List<Uri> GetImsEndpointAddresses()
	{
		try
		{
			List<Uri> list = new List<Uri>();
			Microsoft.Office.Server.Search.Administration.Topology.QueryProcessingTopologyHandler.GetImsAddresses(this, list);
			return list;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4204064u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetImsEndpointAddresses--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public PopularQueriesExportResults GetPopularQueries(int startQuery, int batchSize, SearchObjectOwner webOwner, SourceRecord source, DateTime timeStamp)
	{
		try
		{
			return Microsoft.Office.Server.Search.Administration.PrepareQueriesForQuerySuggestions.GetPopularQueriesInSource(this, startQuery, batchSize, webOwner.SPWebId, source.Id, timeStamp);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1955847u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetPopularQueries--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public int ImportPopularQueries(SearchObjectOwner webOwner, SourceRecord source, List<PopularQuery> queries, int ownerVolume)
	{
		try
		{
			Microsoft.Office.Server.Search.Administration.PrepareQueriesForQuerySuggestions prepareQueriesForQuerySuggestions = new Microsoft.Office.Server.Search.Administration.PrepareQueriesForQuerySuggestions();
			return prepareQueriesForQuerySuggestions.ImportPopularQueries(this, webOwner.SPSiteSubscriptionId, webOwner.SPSiteId, webOwner.SPWebId, source.Id, queries, ownerVolume);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1955848u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetPopularQueries--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void GetMaxNumberRefinersLimits(out int warningLimit, out int errorLimit)
	{
		try
		{
			warningLimit = (int)GetSetting("Config:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_Refinement_MaxNumRefinersLimitUI_Warning);
			errorLimit = (int)GetSetting("Config:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_Refinement_MaxNumRefinersLimitUI_Error);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2406300u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetMaxNumberRefinersLimits--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public HighlightedString HighlightStringValue(QueryProperties properties, string strValue, bool fLastTermByPrefix)
	{
		try
		{
			LogCorrelationId();
			ISearchQueryServiceApplication searchQueryServiceApplication = CreateQueryInternal(properties);
			return searchQueryServiceApplication.HighlightStringValue(properties, strValue, fLastTermByPrefix);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747875u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::HighlightStringValue--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public HighlightedString HighlightStringValueQuerySuggestions(QueryProperties properties, string strValue, bool fLastTermByPrefix)
	{
		try
		{
			LogCorrelationId();
			ISearchQueryServiceApplication searchQueryServiceApplication = CreateQueryInternal(properties);
			return searchQueryServiceApplication.HighlightStringValueQuerySuggestions(properties, strValue, fLastTermByPrefix);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1717909816u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::HighlightStringValueQuerySuggestions--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public int[] GetClickFrequenciesForUrl(string url, DateTime referenceDate)
	{
		try
		{
			return Microsoft.Office.Server.Search.Query.QueryLogUtility.GetClickFrequenciesForUrlInternal(this, url, referenceDate);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747876u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetClickFrequenciesForUrl--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public string[] GetTopQueryStringsForUrl(string url, int topCount)
	{
		try
		{
			return Microsoft.Office.Server.Search.Query.QueryLogUtility.GetTopQueryStringsForUrlInternal(this, url, topCount);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747877u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetTopQueryStringsForUrl--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	[Obsolete("RecordPageClick should be used instead.")]
	public void RecordClick(QueryInfo Info)
	{
		try
		{
			if (Info == null)
			{
				throw new ArgumentNullException("Info");
			}
			if (Info.LogType != QueryLogType.Query)
			{
				Info.UserName = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName();
				Microsoft.Office.Server.Search.Query.QueryLogger.RecordClick(this, Info);
			}
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747878u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RecordClick--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	internal int GetClientTypeId(string name)
	{
		return ClientTypeMap.GetId(name);
	}

	internal string GetClientType(int id)
	{
		return ClientTypeMap.GetName(id);
	}

	internal int AddClientType(string name)
	{
		return ClientTypeMap.Add(name);
	}

	internal int AddClientType(string name, int id = -1)
	{
		return ClientTypeMap.Add(name, id);
	}

	public void RecordPageImpression(QueryLogPageImpression pageImpression, PageImpressionInfo info)
	{
		try
		{
			Microsoft.Office.Server.Search.Query.QueryLogger.RecordPageImpression(this, pageImpression, info);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(299098u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RecordPageImpression--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void RecordPageClick(QueryLogPageClick click, QueryLogImmediacyInfo immediacy)
	{
		try
		{
			Microsoft.Office.Server.Search.Query.QueryLogger.RecordPageClick(this, click, immediacy);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(299099u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RecordPageClick--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public SearchServiceApplicationInfo GetSearchServiceApplicationInfo()
	{
		try
		{
			List<int> list = new List<int>();
			foreach (SPLanguage globalInstalledLanguage in SPLanguageSettings.GetGlobalInstalledLanguages(15))
			{
				list.Add(globalInstalledLanguage.LCID);
			}
			return new SearchServiceApplicationInfo(base.Id, QueryLoggingEnabled, QuerySuggestionsEnabled, PersonalQuerySuggestionsEnabled, UseSimpleSchemaUI, GetESPConfigProperties(), DefaultSearchProvider, DefaultQueryTimeout, MaxQueryTimeout, MinimumPartialQueryTimeout, MaxKeywordQueryTextLength, SPRegionalSettings.GlobalServerLanguage.LCID, list, SearchCenterUrl, SharedSearchBoxSettings, DiscoveryMaxKeywordQueryTextLength, QueryLogSettings.TenantDailyLimit, AlertsEnabled, DiscoveryMaxRowLimit, MaxRowLimit);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747879u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSearchServiceApplicationInfo--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	bool ISearchQueryServiceApplication.RecordUIQueryDoneEvent(UIQueryLatencyDataBuffer buffer)
	{
		return ((ISearchHealthMonitoringServiceApplication)this).RecordUIQueryDoneEvent(buffer);
	}

	bool ISearchQueryServiceApplication.RecordWebPartQueryDoneEvent(WebPartQueryLatencyDataBuffer buffer)
	{
		return ((ISearchHealthMonitoringServiceApplication)this).RecordWebPartQueryDoneEvent(buffer);
	}

	bool ISearchQueryServiceApplication.RecordOMQueryDoneEvent(OMQueryLatencyDataBuffer buffer)
	{
		return ((ISearchHealthMonitoringServiceApplication)this).RecordOMQueryDoneEvent(buffer);
	}

	bool ISearchQueryServiceApplication.RecordQueryErrorEvent(QueryErrorDataBuffer buffer)
	{
		return ((ISearchHealthMonitoringServiceApplication)this).RecordQueryErrorEvent(buffer);
	}

	public List<QueryParameterSpecification> GetQueryParameterSpecification(SearchObjectFilter filter)
	{
		try
		{
			return QueryRuleDatabaseManager.GetQueryParameterSpecification(filter);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2389890u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetQueryParameterSpecification--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public List<QueryParameterSpecification> GetUpdatedQueryParameterSpecifications(List<Guid> owners, DateTime fromTimestamp)
	{
		try
		{
			return QueryRuleDatabaseManager.GetUpdatedQueryParameterSpecifications(owners, fromTimestamp);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2389891u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetQueryParameterSpecification--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	internal Dictionary<string, string> GetESPConfigProperties()
	{
		if (base.Properties == null)
		{
			return null;
		}
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		string[] names = Enum.GetNames(typeof(FastServiceApplicationProperties));
		string[] array = names;
		foreach (string key in array)
		{
			if (base.Properties.ContainsKey(key) && base.Properties[key] is string value)
			{
				dictionary.Add(key, value);
			}
		}
		return dictionary;
	}

	private void ValidateNonClaimsAuthentication(QueryProperties properties)
	{
		if (properties == null || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(properties.Sid))
		{
			return;
		}
		IClaimsIdentity claimsIdentity = (IClaimsIdentity)Thread.CurrentPrincipal.Identity;
		if (claimsIdentity == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640949u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Error while processing search alert at search service application '{0}'. The current principal identity does not implement IClaimsIdentity.", new object[1] { base.Name }));
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The search alert at search service application '{0}' could not be processed as the current principal identity does not implement IClaimsIdentity.", new object[1] { base.Name }));
		}
		if (claimsIdentity.Claims == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640950u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Error while processing search alert at search service application '{0}'. The claims collection is NULL for the current IClaimsIdentity.", new object[1] { base.Name }));
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The search alert at search service application '{0}' could not be processed as the collection of claims is null for the current IClaimsIdentity.", new object[1] { base.Name }));
		}
		Guid guid = Guid.Empty;
		foreach (Claim claim in claimsIdentity.Claims)
		{
			if (claim != null && claim.ClaimType == SPClaimTypes.FarmId)
			{
				try
				{
					guid = new Guid(claim.Value);
				}
				catch (ArgumentNullException ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640951u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "The search alert at search service application '{0}' could not be processed. because the claim value is null: {1}", new object[2] { base.Name, ex }));
					throw;
				}
				catch (FormatException ex2)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640952u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "The search alert at search service application '{0}' could not be processed because the claim value is not in the format of System.Guid: {1}", new object[2] { base.Name, ex2 }));
					throw;
				}
				break;
			}
		}
		if (guid != Guid.Empty)
		{
			bool flag = false;
			if (farmIdsForAlerts != null)
			{
				foreach (Guid farmIdsForAlert in farmIdsForAlerts)
				{
					if (farmIdsForAlert == guid)
					{
						flag = true;
						break;
					}
				}
			}
			if (!(guid != SPFarm.Local.Id) || flag)
			{
				return;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718640953u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Error while processing search alert at search service application '{0}'. Farm Id '{1}' does not exist in the FarmIdsForAlerts property or is not the local farm id '{2}'.", new object[3]
			{
				base.Name,
				guid.ToString(),
				SPFarm.Local.Id.ToString()
			}));
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Error while processing search alert at search service application '{0}'. Farm Id '{1}' does not exist in the FarmIdsForAlerts property or is not the local farm id '{2}'.", new object[3]
			{
				base.Name,
				guid.ToString(),
				SPFarm.Local.Id.ToString()
			}));
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718562866u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Error while processing search alert at search service application '{0}'. The claim of type FarmId does not exist.", new object[1] { base.Name }));
		throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Error while processing search alert at search service application '{0}'. The claim of type FarmId does not exist.", new object[1] { base.Name }));
	}

	private ISearchQueryServiceApplication CreateQueryInternal(QueryProperties properties, bool executeInvocation = false)
	{
		ValidateNonClaimsAuthentication(properties);
		SPPartitionOptions partitionOptions = SPServiceApplicationUtilities.GetPartitionOptions(this);
		if (properties.PartitionId == Guid.Empty != (partitionOptions == SPPartitionOptions.UnPartitioned))
		{
			throw new Microsoft.Office.Server.Search.Query.PartitionOptionsMismatchException();
		}
		if (properties.ResultsProvider == Microsoft.Office.Server.Search.Query.SearchProvider.Default)
		{
			properties.ResultsProvider = DefaultSearchProvider;
		}
		if (properties.ResultsProvider == Microsoft.Office.Server.Search.Query.SearchProvider.FASTSearch)
		{
			return CreateFASTQueryInternal();
		}
		if (properties is FullTextSqlQueryProperties)
		{
			return CreateFullTextSqlQueryInternal(properties as FullTextSqlQueryProperties);
		}
		if (properties is KeywordQueryProperties)
		{
			return CreateKeywordQueryInternal(properties as KeywordQueryProperties);
		}
		throw new NotSupportedException(properties.GetType().ToString());
	}

	private KeywordQueryInternal CreateKeywordQueryInternal(KeywordQueryProperties properties)
	{
		KeywordQueryInternal keywordQueryInternal = new KeywordQueryInternal(this);
		keywordQueryInternal.QueryProperties = properties;
		return keywordQueryInternal;
	}

	private _ImsQueryInternalType CreateIMSQueryInternal()
	{
		_ImsQueryInternalType imsQueryInternalType = imsQueryInternal;
		if (imsQueryInternalType == null)
		{
			imsQueryInternalType = (imsQueryInternal = new _ImsQueryInternalType(this, new Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsClientSettings
			{
				Id = base.Id,
				ApplicationName = ApplicationName,
				DefaultQueryTimeout = DefaultQueryTimeout,
				ProbeInterval = ProbeInterval,
				ProbeTimeout = ProbeTimeout,
				UseStaticLoadBalancer = true,
				QueryPerformanceCounterManager = QueryPerformanceCounterManager
			}));
		}
		return imsQueryInternalType;
	}

	private FullTextSqlQueryInternal CreateFullTextSqlQueryInternal(FullTextSqlQueryProperties properites)
	{
		FullTextSqlQueryInternal fullTextSqlQueryInternal = new FullTextSqlQueryInternal(this);
		fullTextSqlQueryInternal.QueryProperties = properites;
		return fullTextSqlQueryInternal;
	}

	private Microsoft.Office.Server.Search.Query.FASTQueryInternal CreateFASTQueryInternal()
	{
		return new Microsoft.Office.Server.Search.Query.FASTQueryInternal(this);
	}

	internal ResultTableCollection ExecuteQueryForImsOperator(QueryProperties queryproperties)
	{
		try
		{
			KeywordQueryInternal keywordQueryInternal = CreateKeywordQueryInternal(queryproperties as KeywordQueryProperties);
			return keywordQueryInternal.Execute();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(536659u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::ExecuteQueryForSearchApp--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void ForceCompactGraphIndexOnAllCells()
	{
		SystemClient systemClient = null;
		try
		{
			systemClient = GetSystemClient();
			IIndexControllerManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<IIndexControllerManagementAgent>(systemClient.NodeName, "IndexController");
			IndexSystemModel indexSystemModel = managementAgentClient.GetIndexSystemModel("graphsearchmodel");
			foreach (string item in indexSystemModel.Topology.Fragments())
			{
				foreach (string item2 in indexSystemModel.Topology.CellsInFragment(item))
				{
					string nodeName = indexSystemModel.Topology.NodeFromCell(item2);
					string agentName = string.Format("{0}{1}.GraphServer.GraphIndex", "graphsearchmodel", item2);
					ForceCompactGraphIndexOnSingleCell(systemClient, nodeName, agentName);
				}
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6164742u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Failed to force compaction on graph partitions. Message: {0}, Stacktrace: {1}.", ex3.Message, ex3.StackTrace);
			throw;
		}
		finally
		{
			systemClient?.Disconnect();
		}
	}

	public void ForceCompactGraphIndexOnSingleCell(string nodeName, string agentName)
	{
		SystemClient systemClient = null;
		try
		{
			systemClient = GetSystemClient();
			ForceCompactGraphIndexOnSingleCell(systemClient, nodeName, agentName);
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6164743u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Failed to force compaction on graph partition {0}. Message: {1}, Stacktrace: {2}.", agentName, ex3.Message, ex3.StackTrace);
			throw;
		}
		finally
		{
			systemClient?.Disconnect();
		}
	}

	private void ForceCompactGraphIndexOnSingleCell(SystemClient client, string nodeName, string agentName)
	{
		IGraphServerAgent managementAgentClient = client.GetManagementAgentClient<IGraphServerAgent>(nodeName, agentName);
		managementAgentClient.ForceCompaction();
	}

	private void ThrowIfNotSearchAdmin()
	{
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(this);
	}

	private void ThrowIfSPFSKU()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PowerShell_SPFNotSupported));
		}
	}

	private static bool SequentiallyCompareList<T>(List<T> srcList, List<T> desList)
	{
		if (srcList == null || desList == null)
		{
			if (srcList == null && desList == null)
			{
				return true;
			}
			return false;
		}
		if (srcList.Count != desList.Count)
		{
			return false;
		}
		for (int i = 0; i < srcList.Count; i++)
		{
			if (!srcList[i].Equals(desList[i]))
			{
				return false;
			}
		}
		return true;
	}

	private static void CopyList<T>(List<T> srcList, ref List<T> desList)
	{
		if (srcList == null)
		{
			return;
		}
		if (desList == null)
		{
			desList = new List<T>();
		}
		else
		{
			desList.Clear();
		}
		foreach (T src in srcList)
		{
			desList.Add(src);
		}
	}

	internal static void UpdateIgnoreSPUpdatedConcurrencyException(string description, SearchServiceApplicationUpdateDelegate updateDelegate, SearchServiceApplicationUpdateDelegate retryUpdateDelegate, int retryLimit)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(description))
		{
			throw new ArgumentNullException("description");
		}
		if (updateDelegate == null)
		{
			throw new ArgumentNullException("updateDelegate");
		}
		if (++retryLimit <= 0)
		{
			retryLimit = 1;
		}
		int num = retryLimit;
		while (retryLimit > 0)
		{
			retryLimit--;
			try
			{
				if (retryLimit == num - 1 || retryUpdateDelegate == null)
				{
					updateDelegate();
				}
				else
				{
					retryUpdateDelegate();
				}
				break;
			}
			catch (SPUpdatedConcurrencyException ex)
			{
				if (retryLimit == 0)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199698u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, description + ": Failed to update. Throw SPUpdatedConcurrencyException: " + ex);
					throw;
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199699u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, description + ": Ignore SPUpdatedConcurrencyException and will try again. Attempt - " + retryLimit);
			}
		}
	}

	internal SPObjectStatus GetManagedMetaDataServiceStatus()
	{
		MetadataWebServiceProxy value = SPFarm.Local.Services.GetValue<MetadataWebServiceProxy>();
		if (value.Status != SPObjectStatus.Online)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1622530u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Managed Metadata Web Service {0} (Id:{1}) is not online. Status: {2}", value.Name, value.Id, value.Status);
			return value.Status;
		}
		return SPObjectStatus.Online;
	}

	internal bool GetTermStoreAvailability()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		if (local == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1622533u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Administration web application doesn't exist.");
		}
		else
		{
			using SPSite sPSite = local.Sites["/"];
			if (sPSite != null)
			{
				TaxonomySession taxonomySession = new TaxonomySession(sPSite);
				if (taxonomySession.OfflineTermStoreNames.Count > 0)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1622535u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "At least one TermStore is offline. TermStore: {0}", taxonomySession.OfflineTermStoreNames[0]);
					return false;
				}
				return true;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1622534u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "The central admin site does not exist.");
		}
		return false;
	}

	internal MetadataWebServiceApplicationProxy FindDefaultMMAProxy()
	{
		SPServiceApplicationProxyGroup serviceApplicationProxyGroup = base.ServiceApplicationProxyGroup;
		MetadataWebServiceApplicationProxy result = null;
		int num = 0;
		foreach (SPServiceApplicationProxy proxy in serviceApplicationProxyGroup.Proxies)
		{
			MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = proxy as MetadataWebServiceApplicationProxy;
			if (metadataWebServiceApplicationProxy != null && metadataWebServiceApplicationProxy.IsDefaultKeywordTaxonomy)
			{
				result = metadataWebServiceApplicationProxy;
				num++;
			}
		}
		if (num == 0)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Unable to locate Managed Metadata Proxy which is default keyword taxonomy for SSA {0}", new object[1] { base.Id }));
		}
		if (num > 1)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Expected 1 Managed Metadata Proxy which is default keyword taxonomy for SSA {0}, but located {1}", new object[2] { base.Id, num }));
		}
		return result;
	}

	internal static void ExecuteForEachTaxonomyDatabase(MetadataWebServiceApplicationProxy proxy, Func<Guid, bool> processDatabase)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353472u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Retrieving all databases known to contain taxonomy data");
		List<Guid> allMappedDatabases = proxy.GetAllMappedDatabases();
		allMappedDatabases.Add(Guid.Empty);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353473u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Iterating through {0} databases", allMappedDatabases.Count);
		int num = 0;
		int num2 = 0;
		foreach (Guid item in allMappedDatabases)
		{
			try
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353474u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Processing database with ID '{0}'", item);
				bool flag = processDatabase(item);
				num++;
				if (!flag)
				{
					break;
				}
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353475u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Error processing database '{0}': {1}", item, ex.ToString());
				num2++;
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353476u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Successfully processed {0} databases; errors processing {1} databases", num, num2);
	}

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase CreateSchemaDatabase()
	{
		return new Microsoft.Office.Server.Search.Administration.SchemaDatabase(SearchSettingsDatabaseConnectionString);
	}

	internal Microsoft.Office.Server.Search.Administration.IRankingDatabase CreateRankingDatabase()
	{
		return new Microsoft.Office.Server.Search.Administration.RankingDatabase(this);
	}

	public List<ManagedPropertyInfo> GetManagedProperties()
	{
		return new List<ManagedPropertyInfo>(GetManagedProperties(null, 0, null, useFilterOnAliases: false));
	}

	public ManagedPropertyInfoCollection GetManagedProperties(string filterString, int includeMappedCrawledPropertiesNum, SearchObjectOwner owner)
	{
		try
		{
			return SchemaOperations.GetManagedProperties(filterString, includeMappedCrawledPropertiesNum, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748140u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetManagedProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public ManagedPropertyInfoCollection GetManagedProperties(string filterString, int includeMappedCrawledPropertiesNum, SearchObjectOwner owner, bool useFilterOnAliases)
	{
		try
		{
			return SchemaOperations.GetManagedProperties(filterString, includeMappedCrawledPropertiesNum, owner, useFilterOnAliases);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2188419u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetManagedProperties--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ManagedPropertyInfoCollection QueryManagedProperties(string filterString, int count, string lastPropertyName, bool forward, int includeMappedCrawledPropertiesNum, bool useFilterOnAliases, SearchObjectOwner owner)
	{
		try
		{
			return SchemaOperations.QueryManagedProperties(filterString, count, lastPropertyName, forward, includeMappedCrawledPropertiesNum, useFilterOnAliases, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2360782u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::QueryManagedProperties--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ManagedPropertyInfo CreateManagedProperty(string managedPropertyName, ManagedDataType type, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedPropertyName, "managedPropertyName");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(type, "type");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("CreateManagedProperty");
			return SchemaOperations.CreateManagedProperty(managedPropertyName, type, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365005u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::CreateManagedProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public ManagedPropertyInfo SetManagedPropertyMappings(ManagedPropertyInfo managedProperty, IEnumerable<MappingInfo> mappingCollection, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(mappingCollection, "mappingCollection");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("SetManagedPropertyMappings");
			return SchemaOperations.SetManagedPropertyMappings(managedProperty, mappingCollection, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365006u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetManagedPropertyMappings--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public List<MappingInfo> GetManagedPropertyMappings(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetManagedPropertyMappings(managedProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365007u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetManagedPropertyMappings--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void SetManagedPropertyAliases(ManagedPropertyInfo managedProperty, string[] aliases, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(aliases, "aliases");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("SetManagedPropertyAliases");
			SchemaOperations.SetManagedPropertyAliases(managedProperty, aliases, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365008u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetManagedPropertyAliases--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public string[] GetManagedPropertyAliases(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetManagedPropertyAliases(managedProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365009u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetManagedPropertyAliases--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public ManagedPropertyInfo GetManagedProperty(string managedPropertyName, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedPropertyName, "managedPropertyName");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetManagedProperty(managedPropertyName, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365010u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetManagedProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void DeleteManagedProperty(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("DeleteManagedProperty");
			SchemaOperations.DeleteManagedProperty(managedProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365012u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DeleteManagedProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public ManagedPropertyInfo UpdateManagedProperty(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("UpdateManagedProperty");
			return SchemaOperations.UpdateManagedProperty(managedProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365013u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::UpdateManagedProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public CategoryInfoCollection GetAllCategories(SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetAllCategories(owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365014u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetAllCategories--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public List<CrawledPropertyInfo> QueryCrawledProperties(CategoryInfo category, string findString, int count, Guid lastPropset, string lastPropertyName, bool forward, bool includeManagedMappedProperties, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.QueryCrawledProperties(category, findString, count, lastPropset, lastPropertyName, forward, includeManagedMappedProperties, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365015u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::QueryCrawledProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public List<CrawledPropertyInfo> GetAllCrawledProperties(string filterString, string categoryName, int numManagedPropertyMapping, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetAllCrawledProperties(filterString, categoryName, numManagedPropertyMapping, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365016u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetAllCrawledProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public CrawledPropertyInfo GetCrawledProperty(Guid propertySet, string name, int includeNumSamples, bool includeManagedMappedProperties, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(propertySet, "propertySet");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetCrawledProperty(propertySet, name, includeNumSamples, includeManagedMappedProperties, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365017u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetCrawledProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public CrawledPropertyInfo PromoteImplicitCrawledProperty(CrawledPropertyInfo implicitCrawledProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(implicitCrawledProperty, "implicitCrawledProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.PromoteImplicitCrawledProperty(implicitCrawledProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6113088u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::PromoteCrawledProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public CrawledPropertyInfo UpdateCrawledProperty(CrawledPropertyInfo crawledProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(crawledProperty, "crawledProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(crawledProperty.Name, "crawledProperty.Name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull, 0);
			VerifyCanModifySchema("UpdateCrawledProperty");
			return SchemaOperations.UpdateCrawledProperty(crawledProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365018u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::UpdateCrawledProperty--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void DeleteCategory(CategoryInfo category, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(category, "catInfo");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("DeleteCategory");
			SchemaOperations.DeleteCategory(category, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365019u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DeleteCategory--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public CategoryInfo UpdateCategory(string categoryName, CategoryInfo category, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(categoryName, "categoryName");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(category, "catInfo");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("UpdateCategory");
			return SchemaOperations.UpdateCategory(categoryName, category, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365020u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::UpdateCategory--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void DeleteUnmappedProperties(CategoryInfo category, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(category, "catInfo");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			VerifyCanModifySchema("DeleteUnmappedProperties");
			SchemaOperations.DeleteUnmappedProperties(category, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365021u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DeleteUnmappedProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public List<CrawledPropertyInfo> GetMappedCrawledProperties(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(managedProperty, "managedProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetMappedCrawledProperties(managedProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365022u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetMappedCrawledProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public ManagedPropertyInfoCollection GetMappedManagedProperties(CrawledPropertyInfo crawledProperty, SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(crawledProperty, "crawledProperty");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetMappedManagedProperties(crawledProperty, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1365023u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetMappedManagedPropertiesProperties--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public SearchSchemaConfigurationSettings ExportSchema(SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.ExportSchema(owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public IEnumerable<string> ImportSchema(SearchObjectOwner owner, SearchSchemaConfigurationSettings importSchema)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(importSchema, "importObject");
			VerifyCanModifySchema("ImportSchema");
			return SchemaOperations.ImportSchema(owner, importSchema);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public IEnumerable<string> ImportSchemaWithRestrictions(SearchObjectOwner owner, SearchSchemaConfigurationSettings importSchema)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(importSchema, "importObject");
			VerifyCanModifySchema("ImportSchema");
			return SchemaOperations.ImportSchemaWithRestrictions(owner, importSchema);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public AliasInfoCollection GetAllAliases(SearchObjectOwner owner)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
		return SchemaOperations.GetAllAliases(owner);
	}

	public IEnumerable<string> GetAllFullTextIndexes(SearchObjectOwner owner)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(owner, "owner");
			return SchemaOperations.GetAllFullTextIndexes(owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5837971u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetAllFullTextIndexes--Exception: {0}", ex.ToString());
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	private void VerifyCanModifySchema(string name)
	{
		if (IsPaused() != 0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2115781u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication::{0}--Application is paused, cannot modify schema", name);
			throw new CouldNotModifySchemaException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_CannotModifyWhilePaused));
		}
	}

	void Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication.ProvisionLocal(SPServiceInstance serviceInstance)
	{
		ProvisionLocal(serviceInstance);
	}

	public QueryRuleCollection GetQueryRules(SearchObjectFilter querRuleFilter)
	{
		try
		{
			return QueryRuleDatabaseManager.GetQueryRules(querRuleFilter);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetQueryRules");
			throw;
		}
	}

	public QueryRuleCollection GetQueryRulesBatched(SearchObjectFilter queryRuleFilter, int batchSize, int start, out int totalRules)
	{
		try
		{
			return QueryRuleDatabaseManager.GetQueryRulesBatched(queryRuleFilter, batchSize, start, out totalRules);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetQueryRulesBatched");
			throw;
		}
	}

	public void RemoveQueryRule(QueryRule queryRule)
	{
		try
		{
			queryRule.ReparentChildren();
			QueryRuleDatabaseManager.RemoveQueryRule(queryRule);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "RemoveQueryRule");
			throw;
		}
	}

	public Microsoft.Office.Server.Search.Query.Rules.BestBetCollection GetBestBets(SearchObjectFilter querRuleFilter)
	{
		try
		{
			return QueryRuleDatabaseManager.GetBestBets(querRuleFilter);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetBestBets");
			throw;
		}
	}

	public void RemoveBestBet(Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet)
	{
		try
		{
			QueryRuleDatabaseManager.RemoveBestBet(bestBet);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "RemoveBestBet");
			throw;
		}
	}

	public void CommitBestBet(ref Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet)
	{
		try
		{
			QueryRuleDatabaseManager.CommitBestBet(ref bestBet);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "CommitBestBet");
			throw;
		}
	}

	public UserSegmentCollection GetUserSegments(SearchObjectFilter userSegmentFilter)
	{
		try
		{
			return QueryRuleDatabaseManager.GetUserSegments(userSegmentFilter);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetUserSegments");
			throw;
		}
	}

	public void RemoveUserSegment(UserSegment userSegment)
	{
		try
		{
			QueryRuleDatabaseManager.RemoveUserSegment(userSegment);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "RemoveUserSegment");
			throw;
		}
	}

	public void CommitUserSegment(ref UserSegment userSegment)
	{
		try
		{
			QueryRuleDatabaseManager.CommitUserSegment(ref userSegment);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "CommitUserSegment");
			throw;
		}
	}

	public void UpdateQueryRuleActiveStatus(QueryRule queryRule)
	{
		try
		{
			queryRule.ReparentChildren();
			QueryRuleDatabaseManager.UpdateQueryRuleActiveStatus(queryRule);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "ChangeQueryRuleActiveStatus");
			throw;
		}
	}

	public void CommitQueryRule(ref QueryRule queryRule)
	{
		try
		{
			queryRule.ReparentChildren();
			QueryRuleDatabaseManager.CommitQueryRule(ref queryRule);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "CommitQueryRule");
			throw;
		}
	}

	public void CommitQueryRuleGroup(ref QueryRuleGroup queryRuleGroup)
	{
		try
		{
			queryRuleGroup.ReparentChildren();
			QueryRuleDatabaseManager.CommitQueryRuleGroup(ref queryRuleGroup);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "CommitQueryRuleGroup");
			throw;
		}
	}

	public void RemoveQueryRuleGroup(QueryRuleGroup queryRuleGroup)
	{
		try
		{
			queryRuleGroup.ReparentChildren();
			QueryRuleDatabaseManager.RemoveQueryRuleGroup(queryRuleGroup);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "RemoveQueryRuleGroup");
			throw;
		}
	}

	public QueryRuleGroupCollection GetQueryRuleGroups(SearchObjectFilter queryRuleGroupFilter)
	{
		try
		{
			return QueryRuleDatabaseManager.GetQueryRuleGroups(queryRuleGroupFilter);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetQueryRuleGroups");
			throw;
		}
	}

	public QueryRuleGroupCollection GetQueryRuleGroupsBatched(SearchObjectFilter queryRuleGroupFilter, int batchSize, int start, out int totalRuleGroups)
	{
		try
		{
			return QueryRuleDatabaseManager.GetQueryRuleGroupsBatched(queryRuleGroupFilter, batchSize, start, out totalRuleGroups);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetQueryRuleGroupsBatched");
			throw;
		}
	}

	public IEnumerable<string> GetExistingResultTableTypes(SearchObjectFilter queryRuleFilter)
	{
		try
		{
			return QueryRuleDatabaseManager.GetExistingResultTableTypes(queryRuleFilter);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetExistingResultTableTypes");
			throw;
		}
	}

	public ScopesManagerInfo GetScopesManagerInfo()
	{
		try
		{
			return ScopesAdministrationDatabase.GetScopesManagerInfo();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747881u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopesManagerInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public VolatileScopesManagerInfo GetVolatileScopesManagerInfo()
	{
		try
		{
			return ScopesAdministrationDatabase.GetVolatileScopesManagerInfo();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747882u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetVolatileScopesManagerInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetScopesManagerInfo(ScopesManagerInfo scopesManagerInfo)
	{
		try
		{
			ThrowIfNotSearchAdmin();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scopesManagerInfo, "scopesManagerInfo");
			ScopesAdministrationDatabase.SetScopesManagerInfo(scopesManagerInfo);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747883u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetScopesManagerInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void StartScopesCompilation()
	{
		try
		{
			ThrowIfNotSearchAdmin();
			ScopesAdministrationDatabase.StartScopesCompilation();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747884u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::StartScopesCompilation--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetScopesCount()
	{
		try
		{
			ThrowIfNotSearchAdmin();
			return ScopesAdministrationDatabase.GetScopesCount();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747885u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopesCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetVisibleScopesCount()
	{
		try
		{
			ThrowIfNotSearchAdmin();
			return ScopesAdministrationDatabase.GetVisibleScopesCount();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747886u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetVisibleScopesCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<ScopeInfo> GetScopesInfo()
	{
		try
		{
			return ScopesAdministrationDatabase.GetScopesInfo();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747887u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopesInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<ScopeInfo> GetScopesForConsumer(string consumerName)
	{
		try
		{
			return ScopesAdministrationDatabase.GetScopesForConsumer(consumerName);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747888u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopesForConsumer--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<ScopeInfo> GetUnusedScopesForConsumer(string consumerName)
	{
		try
		{
			return ScopesAdministrationDatabase.GetUnusedScopesForConsumer(consumerName);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747889u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetUnusedScopesForConsumer--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetScopeIDFromName(string consumerName, string name)
	{
		try
		{
			return ScopesAdministrationDatabase.GetScopeIDFromName(consumerName, name);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747890u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopeIDFromName--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetDisplayGroupsCount()
	{
		try
		{
			return ScopesAdministrationDatabase.GetDisplayGroupsCount();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747891u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetDisplayGroupsCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<DisplayGroupInfo> GetDisplayGroupsInfo()
	{
		try
		{
			return ScopesAdministrationDatabase.GetDisplayGroupsInfo();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747892u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetDisplayGroupsInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<DisplayGroupInfo> GetDisplayGroupsForConsumer(string consumerName)
	{
		try
		{
			return ScopesAdministrationDatabase.GetDisplayGroupsForConsumer(consumerName);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747893u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetDisplayGroupsForConsumer--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetDisplayGroupIDFromName(string consumerName, string name)
	{
		try
		{
			return ScopesAdministrationDatabase.GetDisplayGroupIDFromName(consumerName, name);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747894u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetDisplayGroupIDFromName--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int AddScope(ScopeInfo scopeInfo, out int statusCode)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scopeInfo, "scopeInfo");
			if (scopeInfo.ConsumerName.Equals("shared"))
			{
				ThrowIfNotSearchAdmin();
			}
			return ScopesAdministrationDatabase.AddScope(scopeInfo, out statusCode);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747895u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddScope--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void DropScope(int scopeId)
	{
		try
		{
			ScopesAdministrationDatabase.DropScope(scopeId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747896u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DropScope--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<int> GetContainingDisplayGroups(int scopeId)
	{
		try
		{
			return ScopesAdministrationDatabase.GetContainingDisplayGroups(scopeId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747897u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetContainingDisplayGroups--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ScopeInfo GetScopeInfo(int scopeId)
	{
		try
		{
			return ScopesAdministrationDatabase.GetScopeInfo(scopeId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684747898u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopeInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ScopeInfo GetVolatileScopeInfo(int scopeId)
	{
		try
		{
			return ScopesAdministrationDatabase.GetVolatileScopeInfo(scopeId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748080u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetVolatileScopeInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetScopeInfo(ScopeInfo scopeInfo)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scopeInfo, "scopeInfo");
			if (scopeInfo.ConsumerName.Equals("shared"))
			{
				ThrowIfNotSearchAdmin();
			}
			ScopesAdministrationDatabase.SetScopeInfo(scopeInfo);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748081u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetScopeInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetRulesCount(int scopeId, out int statusCode)
	{
		try
		{
			return ScopesAdministrationDatabase.GetRulesCount(scopeId, out statusCode);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748082u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetRulesCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<RuleInfo> GetRulesInfo(int scopeId, out int statusCode)
	{
		try
		{
			return ScopesAdministrationDatabase.GetRulesInfo(scopeId, out statusCode);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748083u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetRulesInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int AddRule(RuleInfo ruleInfo, int scopeId)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ruleInfo, "ruleInfo");
			return ScopesAdministrationDatabase.AddRule(ruleInfo, scopeId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748084u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddRule--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void DropRule(int ruleId)
	{
		try
		{
			ScopesAdministrationDatabase.DropRule(ruleId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748085u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DropRule--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public RuleInfo GetRuleInfo(int ruleId)
	{
		try
		{
			return ScopesAdministrationDatabase.GetRuleInfo(ruleId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748086u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetRuleInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetRuleInfo(RuleInfo ruleInfo)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ruleInfo, "ruleInfo");
			ScopesAdministrationDatabase.SetRuleInfo(ruleInfo);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748087u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetRuleInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int AddDisplayGroup(DisplayGroupInfo displayGroupInfo, out int statusCode)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(displayGroupInfo, "displayGroupInfo");
			return ScopesAdministrationDatabase.AddDisplayGroup(displayGroupInfo, out statusCode);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748088u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddDisplayGroup--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void DropDisplayGroup(int displayGroupId)
	{
		try
		{
			ScopesAdministrationDatabase.DropDisplayGroup(displayGroupId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748089u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DropDisplayGroup--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public DisplayGroupInfo GetDisplayGroupInfo(int displayGroupId)
	{
		try
		{
			return ScopesAdministrationDatabase.GetDisplayGroupInfo(displayGroupId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748129u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetDisplayGroupInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetDisplayGroupInfo(DisplayGroupInfo displayGroupInfo)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(displayGroupInfo, "displayGroupInfo");
			ScopesAdministrationDatabase.SetDisplayGroupInfo(displayGroupInfo);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748130u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetDisplayGroupInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<int> GetDisplayGroupListInfo(int displayGroupId)
	{
		try
		{
			return ScopesAdministrationDatabase.GetDisplayGroupListInfo(displayGroupId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748131u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetDisplayGroupListInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetDisplayGroupListInfo(int displayGroupId, List<int> scopeIds)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(scopeIds, "scopeIds");
			ScopesAdministrationDatabase.SetDisplayGroupListInfo(displayGroupId, scopeIds);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748132u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetDisplayGroupListInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void DeleteConsumer(string consumerName)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(consumerName, "consumerName", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty, int.MaxValue);
			ScopesAdministrationDatabase.DropConsumer(consumerName);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748133u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DeleteConsumer--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int AddConsumer(string consumerName)
	{
		try
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(consumerName, "consumerName", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty, int.MaxValue);
			return ScopesAdministrationDatabase.AddConsumer(consumerName);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748134u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddConsumer--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public string GetSearchApplicationDisplayName()
	{
		try
		{
			return DisplayName;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748135u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSearchApplicationDisplayName--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<string> GetConsumers()
	{
		try
		{
			return ScopesAdministrationDatabase.GetConsumers();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748136u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetConsumers--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetScopeRowCount(string scopeName, Guid consumerId)
	{
		return GetRowCountForQuery("scope:\"" + ScopesManager.EncodeForUseAsQueryLiteral(scopeName) + "\"", scopeName, consumerId);
	}

	private int GetRowCountForQuery(string query, string scopeName, Guid consumerId)
	{
		try
		{
			KeywordQueryProperties keywordQueryProperties = new KeywordQueryProperties(setDefaults: true);
			keywordQueryProperties.SiteId = consumerId;
			keywordQueryProperties.SelectProperties.Add("WorkId");
			keywordQueryProperties.SelectProperties.Add("Title");
			keywordQueryProperties.ContractVersion = Microsoft.Office.Server.Search.Utilities.SPSearchUtility.O14ContractVersion;
			Guid guid = Guid.NewGuid();
			keywordQueryProperties.Id = guid.ToString();
			keywordQueryProperties.CorrelationId = Microsoft.Office.Server.Diagnostics.ULS.CorrelationGetVisibleID();
			keywordQueryProperties.QueryText = query;
			keywordQueryProperties.EnableQueryRules = false;
			keywordQueryProperties.BypassResultTypes = true;
			keywordQueryProperties.ProcessBestBets = false;
			keywordQueryProperties.ProcessPersonalFavorites = false;
			Microsoft.Office.Server.Search.Query.ScopeCache scopeCache = Microsoft.Office.Server.Search.Query.ScopeCache.GetScopeCache(this);
			ScopeInformation scope = null;
			scopeCache.TryGetSharedScope(0, out scope);
			Guid sourceId = new Guid("8413CD39-2156-4E00-B54D-11EFD9ABDB89");
			if (scope.Name.Equals(scopeName))
			{
				sourceId = new Guid("B09A7990-05EA-4AF9-81EF-EDFAB16C4E31");
			}
			keywordQueryProperties.SourceId = sourceId;
			ResultTableCollection resultTableCollection = Execute(keywordQueryProperties);
			return resultTableCollection.Filter(guid.ToString(), "TableType", KnownTableTypes.RelevantResults).FirstOrDefault()?.TotalRows ?? 0;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748137u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetScopeRowCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetUrlRuleCount(string matchString)
	{
		return GetRowCountForQuery("site:\"" + ScopesManager.EncodeForUseAsQueryLiteral(matchString) + "\"", string.Empty, Guid.Empty);
	}

	public int GetPropertyQueryRuleCount(string propertyName, string propertyValue)
	{
		return GetRowCountForQuery(propertyName + "=\"" + ScopesManager.EncodeForUseAsQueryLiteral(propertyValue) + "\"", string.Empty, Guid.Empty);
	}

	public string GetContentSourceNameFromID(int contentSourceID)
	{
		try
		{
			Content content = new Content(this);
			ContentSource contentSource = content.ContentSources[contentSourceID];
			return contentSource.Name;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1975262u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetContentSourceNameFromID--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<string> GetContentSourceNames()
	{
		try
		{
			Content content = new Content(this);
			List<string> list = new List<string>();
			foreach (ContentSource contentSource in content.ContentSources)
			{
				list.Add(contentSource.Name);
			}
			return list;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748141u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetContentSourceNames--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public List<string> GetChangedConsumers(ref long lastChangeTimeStamp)
	{
		try
		{
			return ScopesAdministrationDatabase.GetChangedConsumers(ref lastChangeTimeStamp);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748142u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetChangedConsumers--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ConsumerInfo GetConsumerInformation(string consumerName)
	{
		try
		{
			return ScopesAdministrationDatabase.GetConsumerInformation(consumerName);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748143u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetConsumerInformation--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public string GetSearchApplicationName()
	{
		try
		{
			return base.Name;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748144u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSearchApplicationName--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Keyword GetSpecialTerm(string term, string consumerGroupId)
	{
		try
		{
			return SpecialTermDatabase.GetSpecialTerm(term, consumerGroupId);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748145u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSpecialTerm--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.SpecialTerm_NotFound, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_NotFound)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748146u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSpecialTerm--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public void AddSpecialTerm(ref Keyword term, string consumerGroupId)
	{
		try
		{
			SpecialTermDatabase.AddSpecialTerm(ref term, consumerGroupId);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748147u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddSpecialTerm--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.SpecialTerm_DuplicateError, string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_DuplicateError), term.Term)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748148u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddSpecialTerm--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public Dictionary<string, Keyword> GetSpecialTermsInfo(KeywordView view, KeywordFilter filter, string value, string consumerGpId)
	{
		try
		{
			return SpecialTermDatabase.GetSpecialTermsInfo(view, filter, value, consumerGpId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748149u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSpecialTermsInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetSpecialTermsCount(KeywordView view, KeywordFilter filter, string value, string consumerGpId)
	{
		try
		{
			return SpecialTermDatabase.GetSpecialTermsCount(view, filter, value, consumerGpId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748150u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSpecialTermsCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void DropSpecialTerm(Keyword term)
	{
		try
		{
			SpecialTermDatabase.DropSpecialTerm(term);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748151u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DropSpecialTerm--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetSpecialTermInfo(Keyword term, string consumerGpId)
	{
		try
		{
			SpecialTermDatabase.SetSpecialTermInfo(term, consumerGpId);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748152u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetSpecialTermInfo--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.SpecialTerm_DuplicateError, string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_DuplicateError), term.Term)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748153u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetSpecialTermInfo--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public Dictionary<string, Keyword> GetSpecialTermsInfoForBestBet(BestBet parentBestBet)
	{
		try
		{
			return SpecialTermDatabase.GetSpecialTermsInfoForBestBet(parentBestBet);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748154u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSpecialTermsInfoForBestBet--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetSpecialTermsCountForBestBet(BestBet parentBestBet)
	{
		try
		{
			return SpecialTermDatabase.GetSpecialTermsCountForBestBet(parentBestBet);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748336u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSpecialTermsCountForBestBet--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public BestBet GetBestBet(Uri url, string consumerGpId)
	{
		try
		{
			return SpecialTermDatabase.GetBestBet(url, consumerGpId);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748337u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBet--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.BestBet_NotFound, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_NotFound)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748338u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBet--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public BestBet GetBestBetForSpecialTerm(Uri url, Keyword parentSpecialTerm, string consumerGpId)
	{
		try
		{
			return SpecialTermDatabase.GetBestBetForSpecialTerm(url, parentSpecialTerm, consumerGpId);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748339u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetForSpecialTerm--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.BestBet_NotFound, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_NotFound)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748340u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetForSpecialTerm--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public void AddNewBestBet(ref BestBet bestBet, Keyword specialTerm, int order, string consumerGpId)
	{
		try
		{
			SpecialTermDatabase.AddBestBet(ref bestBet, specialTerm, order, consumerGpId);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748341u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddBestBet--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.BestBet_OrderDuplicationError, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_OrderDuplicationError)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748342u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddBestBet--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public void AddBestBetLink(BestBet bestBet, Keyword parentSpecialTerm, int order)
	{
		try
		{
			SpecialTermDatabase.AddBestBetLink(bestBet, parentSpecialTerm, order);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748343u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddBestBetLink--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.BestBet_OrderDuplicationError, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_OrderDuplicationError)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748344u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddBestBetLink--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public void RemoveBestBetLink(Keyword parentSpecialTerm, BestBet bestBet)
	{
		try
		{
			SpecialTermDatabase.RemoveBestBetLink(parentSpecialTerm, bestBet);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748345u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::RemoveBestBetLink--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Dictionary<Uri, BestBet> GetBestBetsInfoForSpecialTerm(Keyword st, ref ArrayList bestBetIds)
	{
		try
		{
			return SpecialTermDatabase.GetBestBetsInfoForSpecialTerm(st, ref bestBetIds);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748385u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetsInfoForSpecialTerm--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetBestBetsCountForSpecialTerm(Keyword st)
	{
		try
		{
			return SpecialTermDatabase.GetBestBetsCountForSpecialTerm(st);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748386u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetsCountForSpecialTerm--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ArrayList GetBestBetsOrderInfoForSpecialTerm(Keyword st)
	{
		try
		{
			return SpecialTermDatabase.GetBestBetsOrderInfoForSpecialTerm(st);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748387u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetsOrderInfoForSpecialTerm--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Dictionary<Uri, BestBet> GetBestBetsInfo(BestBetFilter filter, string value, string consumerGpId)
	{
		try
		{
			return SpecialTermDatabase.GetBestBetsInfo(filter, value, consumerGpId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748388u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetsInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public int GetBestBetsCount(BestBetFilter filter, string value, string consumerGpId)
	{
		try
		{
			return SpecialTermDatabase.GetBestBetsCount(filter, value, consumerGpId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748389u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetBestBetsCount--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void SetBestBetInfo(BestBet bestBet, string consumerGpId)
	{
		try
		{
			SpecialTermDatabase.SetBestBetInfo(bestBet, consumerGpId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748390u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetBestBetInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void UpdateBestBetsOrder(Keyword parentSpecialTerm, ArrayList bestBetIds)
	{
		try
		{
			SpecialTermDatabase.UpdateBestBetsOrder(parentSpecialTerm, bestBetIds);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748391u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::UpdateBestBetsOrder--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Synonym GetSynonym(string term, Keyword parentSpecialTerm)
	{
		try
		{
			return SpecialTermDatabase.GetSynonym(term, parentSpecialTerm);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748392u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSynonym--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.Synonym_NotFound, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Synonym_NotFound)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748393u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSynonym--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public int GetSynonymsCountForSpecialTerm(Keyword parentSpecialTerm)
	{
		try
		{
			return SpecialTermDatabase.GetSynonymsCountForSpecialTerm(parentSpecialTerm);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748394u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSynonymsCountForSpecialTerm--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void AddSynonym(Synonym syn, Keyword parentSpecialTerm)
	{
		try
		{
			SpecialTermDatabase.AddSynonym(syn, parentSpecialTerm);
		}
		catch (ArgumentException ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748395u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddSynonym--Exception: {0}", ex.ToString());
			throw new FaultException<SearchServiceApplicationFault>(new SearchServiceApplicationFault(SearchServiceApplicationFaultType.SpecialTerm_DuplicateError, string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_DuplicateError), syn.Term)));
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748396u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::AddSynonym--Exception: {0}", ex2.ToString());
			throw;
		}
	}

	public void DropSynonym(Synonym syn, Keyword parentSpecialTerm)
	{
		try
		{
			SpecialTermDatabase.DropSynonym(syn, parentSpecialTerm);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748397u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::DropSynonym--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Dictionary<string, Synonym> GetSynonymsInfoSpecialTerm(Keyword parentSpecialTerm)
	{
		try
		{
			return SpecialTermDatabase.GetSynonymsInfoSpecialTerm(parentSpecialTerm);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748398u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSynonymsInfoSpecialTerm--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void AddResultSource(SourceRecord source)
	{
		try
		{
			QueryPipelineDatabase.AddResultSource(source);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "AddResultSource");
			throw;
		}
	}

	public void DeleteResultSource(string sourceName, SearchObjectOwner owner)
	{
		try
		{
			QueryPipelineDatabase.DeleteResultSource(sourceName, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "DeleteResultSource");
			throw;
		}
	}

	public SourceRecord UpdateResultSource(SourceRecord source)
	{
		try
		{
			return QueryPipelineDatabase.UpdateResultSource(source);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "UpdateResultSource");
			throw;
		}
	}

	public DateTime? UpdateResultSourceActiveValue(Guid sourceId, SearchObjectOwner owner, bool active)
	{
		try
		{
			return QueryPipelineDatabase.UpdateResultSourceActiveValue(sourceId, owner, active);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "UpdateResultSourceActiveValue");
			throw;
		}
	}

	public SourceRecord GetResultSourceById(Guid sourceId, SearchObjectOwner owner)
	{
		try
		{
			return QueryPipelineDatabase.GetResultSourceById(sourceId, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetResultSourceById");
			throw;
		}
	}

	public SourceRecord GetResultSourceByName(string name, SearchObjectOwner owner)
	{
		try
		{
			return QueryPipelineDatabase.GetResultSourceByName(name, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetResultSourceByName");
			throw;
		}
	}

	public List<SourceRecord> GetResultSourceList(SearchObjectFilter filter, bool includeInactive)
	{
		try
		{
			return QueryPipelineDatabase.GetResultSourceList(filter, includeInactive);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetResultSourceList");
			throw;
		}
	}

	public List<SourceRecord> GetResultSourceListWithDefault(SearchObjectFilter filter, bool includeInactive, out SourceRecord defaultSource)
	{
		try
		{
			return QueryPipelineDatabase.GetResultSourceListWithDefault(filter, includeInactive, out defaultSource);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetResultSourceList");
			throw;
		}
	}

	public SourceRecord GetDefaultResultSource(SearchObjectOwner owner)
	{
		try
		{
			return QueryPipelineDatabase.GetDefaultResultSource(owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetDefaultResultSource");
			throw;
		}
	}

	public SourceRecord UpdateDefaultResultSource(Guid sourceId, SearchObjectOwner owner)
	{
		try
		{
			return QueryPipelineDatabase.UpdateDefaultResultSource(sourceId, owner);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetDefaultResultSource");
			throw;
		}
	}

	public List<Microsoft.Office.Server.Search.Administration.Query.SearchProvider> GetSearchProviderList()
	{
		try
		{
			return QueryPipelineDatabase.GetSearchProviderList();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetSearchProviderList");
			throw;
		}
	}

	public IDictionary<Guid, string> GetResultSourceNamesByIds(IEnumerable<Guid> sourceIds)
	{
		try
		{
			return QueryPipelineDatabase.GetResultSourceNamesByIds(sourceIds);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetResultSourceNamesByIds");
			throw;
		}
	}

	public long GetLastLocationConfigurationUpdate(long oldUpdateStamp)
	{
		try
		{
			return FederationDatabase.GetLastLocationConfigurationUpdate(oldUpdateStamp);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748399u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetLastLocationConfigurationUpdate--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public string GetLocationDescription(int id)
	{
		try
		{
			return FederationDatabase.GetLocationDescription(id);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748400u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetLocationDescription--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void AddNewLocationConfiguration(LocationConfiguration configuration)
	{
		LocationConfiguration.ThrowNotSupportedExceptionOnUpdateFromLegacyOM();
	}

	public void UpdateLocationConfiguration(LocationConfiguration configuration)
	{
		LocationConfiguration.ThrowNotSupportedExceptionOnUpdateFromLegacyOM();
	}

	public void PutLocationVisualization(int id, Visualization visualization, bool shouldFirstDeleteAllVisualisations)
	{
		LocationConfiguration.ThrowNotSupportedExceptionOnUpdateFromLegacyOM();
	}

	public bool DeleteLocationConfiguration(int id)
	{
		LocationConfiguration.ThrowNotSupportedExceptionOnUpdateFromLegacyOM();
		return false;
	}

	public Dictionary<string, Visualization> GetSharepointLocationVisualizations(int id)
	{
		try
		{
			return FederationDatabase.GetSharepointLocationVisualizations(id);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748405u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSharepointLocationVisualizations--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Dictionary<string, Visualization> GetLocationVisualizations(int id)
	{
		try
		{
			return (Dictionary<string, Visualization>)FederationDatabase.GetLocationVisualisations(id);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748406u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetLocationVisualizations--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public LocationConfiguration[] GetLocationConfigurations(out long lastUpdate, out bool useCrawlProxy)
	{
		try
		{
			return FederationDatabase.GetLocationConfigurations(out lastUpdate, out useCrawlProxy);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748407u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetLocationConfigurations--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public SearchProxyInfo GetProxyInfo()
	{
		try
		{
			return new SearchProxyInfo(SearchService.UseCrawlProxyForFederation, SearchService.WebProxy);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684748408u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetProxyInfo--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public ResultItemType AddResultItemType(ResultItemType type, bool WrapExceptionsForProxy = false)
	{
		try
		{
			return type.SaveToDatabase(ResultItemTypeDatabase);
		}
		catch (Exception ex)
		{
			if (WrapExceptionsForProxy)
			{
				Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "AddResultItemType");
			}
			throw;
		}
	}

	public ICollection<ResultItemType> GetResultItemTypes(int? id, Guid? internalID, SearchObjectOwner owner, bool IncludeHigherLevel, bool WrapExceptionsForProxy = false)
	{
		try
		{
			return ResultItemTypeDatabase.GetResultItemTypes(id, internalID, owner, IncludeHigherLevel);
		}
		catch (Exception ex)
		{
			if (WrapExceptionsForProxy)
			{
				Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "GetResultItemTypes");
			}
			throw;
		}
	}

	public ResultItemType UpdateResultItemType(ResultItemType type, bool WrapExceptionsForProxy = false)
	{
		try
		{
			return type.SaveToDatabase(ResultItemTypeDatabase);
		}
		catch (Exception ex)
		{
			if (WrapExceptionsForProxy)
			{
				Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "UpdateResultItemType");
			}
			throw;
		}
	}

	public void DeleteResultItemType(ResultItemType type, bool WrapExceptionsForProxy = false)
	{
		try
		{
			type.DropFromDatabase(ResultItemTypeDatabase);
		}
		catch (Exception ex)
		{
			if (WrapExceptionsForProxy)
			{
				Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleKnownQueryPipelineExceptionsInSsa(ex, "DeleteResultItemType");
			}
			throw;
		}
	}

	public bool IsAnyResultItemTypeChanged(DateTime since, out DateTime nextModifiedSince)
	{
		try
		{
			return ResultItemTypeDatabase.IsAnyModified(since, out nextModifiedSince);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1955660u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::ResultItemTypeDatabase.IsAnyModified--Exception: {0}", ex);
			throw;
		}
	}

	public UserPreferenceSerializeHelper GetUserPreferenceSerializeHelper(byte[] userID)
	{
		try
		{
			SqlSession searchSettingsStoreSqlSession = SearchSettingsStoreSqlSession;
			return UserPreferenceSerializeHelper.GetUserPreferenceSerializeHelper(searchSettingsStoreSqlSession, Guid.Empty, userID);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1701590633u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetUserPreferenceSerializeHelper--Exception: {0}", ex);
			throw;
		}
	}

	public int SetUserPreferenceSerializeHelper(byte[] userID, UserPreferenceSerializeHelper preference)
	{
		try
		{
			SqlSession searchSettingsStoreSqlSession = SearchSettingsStoreSqlSession;
			return UserPreferenceSerializeHelper.SetUserPreferenceSerializeHelper(searchSettingsStoreSqlSession, userID, preference);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1701590634u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetUserPreferenceSerializeHelper--Exception: {0}", ex);
			throw;
		}
	}

	public UserPreferenceSerializeHelper GetUserPreferenceSerializeHelperForTenant(Guid tenantId, byte[] userID)
	{
		try
		{
			SqlSession searchSettingsStoreSqlSession = SearchSettingsStoreSqlSession;
			return UserPreferenceSerializeHelper.GetUserPreferenceSerializeHelper(searchSettingsStoreSqlSession, tenantId, userID);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2142792u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetUserPreferenceSerializeHelpert--Exception: {0}", ex);
			throw;
		}
	}

	public int SetUserPreferenceSerializeHelperSuggestionSettings(Guid tenantId, byte[] userID, string strUserName, bool fEnableQuerySuggestions, bool fEnablePersonalSuggestions, UserPreferenceSerializeHelper preference)
	{
		try
		{
			SqlSession searchSettingsStoreSqlSession = SearchSettingsStoreSqlSession;
			return UserPreferenceSerializeHelper.SetUserPreferenceSerializeHelper(searchSettingsStoreSqlSession, tenantId, userID, strUserName, fEnableQuerySuggestions, fEnablePersonalSuggestions, preference);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1679440u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetUserPreferenceSerializeHelperSuggestionSettings--Exception: {0}", ex);
			throw;
		}
	}

	public int ClearUserClickHistory(Guid tenantId, byte[] userID, string strUserName, UserPreferenceSerializeHelper preference)
	{
		if (Microsoft.Office.Server.Diagnostics.ULS.ShouldTrace(Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4794591u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication::ClearUserClickHistory called for user '{0}'", strUserName);
		}
		try
		{
			SqlSession searchSettingsStoreSqlSession = SearchSettingsStoreSqlSession;
			return UserPreferenceSerializeHelper.ClearUserClickHistory(searchSettingsStoreSqlSession, tenantId, userID, strUserName, preference);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(833614u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::ClearUserClickHistory--Exception: {0}", ex);
			throw;
		}
	}

	internal static string GetTenantUserKey(string tenantId, string userName)
	{
		return tenantId + "|" + userName;
	}

	public List<AuthorityPage> GetAuthorityPages(SearchObjectOwner owner)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		return ranking.GetAuthorityPages();
	}

	public void AddAuthorityPage(SearchObjectOwner owner, string url, int level)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.AddAuthorityPage(url, level);
	}

	public void DeleteAuthorityPage(SearchObjectOwner owner, string url)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.DeleteAuthorityPage(url);
	}

	public void UpdateAuthorityPageUrl(SearchObjectOwner owner, string oldUrl, string newUrl)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.UpdateAuthorityPageUrl(oldUrl, newUrl);
	}

	public List<DemotedSite> GetDemotedSites(SearchObjectOwner owner)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		return ranking.GetDemotedSites();
	}

	public void AddDemotedSite(SearchObjectOwner owner, string url)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.AddDemotedSite(url);
	}

	public void DeleteDemotedSite(SearchObjectOwner owner, string url)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.DeleteDemotedSite(url);
	}

	public List<string> GetQuerySuggestionCandidates(SearchObjectOwner owner, Guid sourceId)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		return ranking.GetQuerySuggestionCandidates(sourceId);
	}

	public List<int> GetLanguageResources(SearchObjectOwner owner)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		return ranking.GetLanguageResources();
	}

	public List<LanguageResourcePhrase> GetLanguagePhrases(SearchObjectOwner owner, LanguageResourceType type, CultureInfo culture)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		return ranking.GetLanguagePhrases(type, culture);
	}

	public void AddLanguageResourcePhrase(SearchObjectOwner owner, LanguageResourcePhrase languageResourcePhrase)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.AddLanguageResourcePhrase(languageResourcePhrase);
	}

	public void RemoveLanguageResourcePhrase(SearchObjectOwner owner, LanguageResourcePhrase languageResourcePhrase)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.RemoveLanguageResourcePhrase(languageResourcePhrase);
	}

	public List<RankingModel> GetRankingModels(SearchObjectOwner owner, RankingFilter rankingFilter)
	{
		Ranking ranking = new Ranking(this, rankingFilter, owner);
		return ranking.GetRankingModels();
	}

	public void AddRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.AddRankingModel(model);
	}

	public void UpdateRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.UpdateRankingModel(model);
	}

	public void RemoveRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.RemoveRankingModel(model);
	}

	public void MakeDefaultRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		Ranking ranking = new Ranking(this, RankingFilter.Administration, owner);
		ranking.MakeDefault(model);
	}

	public int GetSiteCollectionUpgradeStatus(Guid tenantId, Guid spSiteId, out SiteSettingsUpgradeStatus status)
	{
		int num = -1;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetSiteCollectionUpgradeStatus");
			sqlCommand.CommandTimeout = 0;
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = tenantId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = spSiteId;
			sqlCommand.Parameters.Add("@Timeout", SqlDbType.SmallInt).Value = minutesBeforeAbortingUpgradeSiteSettings;
			sqlCommand.Parameters.Add("@UpgradeStatus", SqlDbType.SmallInt).Direction = ParameterDirection.Output;
			SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
			status = (SiteSettingsUpgradeStatus)(short)sqlCommand.Parameters["@UpgradeStatus"].Value;
			return (int)sqlCommand.Parameters["@ReturnValue"].Value;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1394831u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSiteCollectionUpgradeStatus--Exception: {0}", ex);
			throw;
		}
	}

	public int SetSiteCollectionUpgradeStatus(Guid tenantId, Guid spSiteId, SiteSettingsUpgradeStatus status, int statusChangeSequence, out SiteSettingsUpgradeStatus originalStatus, out int newStatusChangeSequence)
	{
		int num = -1;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetSiteCollectionUpgradeStatus");
			sqlCommand.CommandTimeout = 0;
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = tenantId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = spSiteId;
			sqlCommand.Parameters.Add("@Timeout", SqlDbType.SmallInt).Value = minutesBeforeAbortingUpgradeSiteSettings;
			sqlCommand.Parameters.Add("@NewUpgradeStatus", SqlDbType.SmallInt).Value = status;
			sqlCommand.Parameters.Add("@StatusChangeSequence", SqlDbType.Int).Value = statusChangeSequence;
			sqlCommand.Parameters.Add("@OriginalUpgradeStatus", SqlDbType.SmallInt).Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add("@NewStatusChangeSequence", SqlDbType.Int).Direction = ParameterDirection.Output;
			SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
			originalStatus = (SiteSettingsUpgradeStatus)(short)sqlCommand.Parameters["@OriginalUpgradeStatus"].Value;
			newStatusChangeSequence = (int)sqlCommand.Parameters["@NewStatusChangeSequence"].Value;
			return (int)sqlCommand.Parameters["@ReturnValue"].Value;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1394832u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::SetSiteCollectionUpgradeStatus--Exception: {0}", ex);
			throw;
		}
	}

	public AlertManagerInfo GetSearchAlertManagerInfo()
	{
		try
		{
			AlertManagerInfo alertManagerInfo = new AlertManagerInfo();
			alertManagerInfo.SearchAlertsEnabled = AlertsEnabled;
			alertManagerInfo.SearchAlertNotificationQuota = AlertNotificationQuota;
			alertManagerInfo.SearchAlertNotificationFormatVersion = alertNotificationFormatVersion;
			return alertManagerInfo;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718641200u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSearchAlertManagerInfo--Exception: {0}", ex);
			throw;
		}
	}

	public string GetSearchAlertNotificationFormat()
	{
		try
		{
			return alertNotificationFormat;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1718641201u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetSearchAlertNotificationFormat--Exception: {0}", ex);
			throw;
		}
	}

	public List<QueryClientTypeMapping> GetQueryClientTypeMappings(SearchObjectOwner owner)
	{
		return QueryClientTypeDatabaseManager.GetQueryClientTypeMappings(owner);
	}

	public QueryClientTypeMapping GetQueryClientTypeMappingById(int clientTypeId, SearchObjectOwner owner)
	{
		return QueryClientTypeDatabaseManager.GetQueryClientTypeMappingById(clientTypeId, owner);
	}

	public QueryClientTypeMapping GetQueryClientTypeMappingByName(string clientType, SearchObjectOwner owner)
	{
		return QueryClientTypeDatabaseManager.GetQueryClientTypeMappingByName(clientType, owner);
	}

	public List<QueryClientTypeMapping> GetQueryClientTypeMappingsByThrottlingTier(QueryThrottlingTier tier, SearchObjectOwner owner)
	{
		return QueryClientTypeDatabaseManager.GetQueryClientTypeMappingsByThrottlingTier(tier, owner);
	}

	public void CommitQueryClientTypeMapping(QueryClientTypeMapping clientTypeMapping)
	{
		QueryClientTypeDatabaseManager.CommitQueryClientTypeMapping(clientTypeMapping);
	}

	public void DeleteQueryClientTypeMapping(QueryClientTypeMapping clientTypeMapping)
	{
		QueryClientTypeDatabaseManager.DeleteQueryClientTypeMapping(clientTypeMapping);
	}

	public bool IsQueryThrottlingEnabled()
	{
		if (!latencyBasedQueryThrottling && !cpuBasedQueryThrottling)
		{
			return loadBasedQueryThrottling;
		}
		return true;
	}

	public void SendAnalyticsUsageEvents(IList<AnalyticsUsageEvent> entriesList)
	{
		AnalyticsServiceApplicationImpl.SendAnalyticsUsageEvents(entriesList);
	}

	public void SendAnalyticsSignals(IList<AnalyticsSignal> signals)
	{
		AnalyticsServiceApplicationImpl.SendAnalyticsSignals(signals);
	}

	public SignalStoreResult SendAnalyticsSignals(IList<AnalyticsSignal> signals, SignalStoreArguments arguments)
	{
		return AnalyticsServiceApplicationImpl.SendAnalyticsSignals(signals, arguments);
	}

	public AnalyticsItemData GetAnalyticsItemData(int eventType, Guid tenantId, Guid siteId, string itemId)
	{
		return AnalyticsServiceApplicationImpl.GetAnalyticsItemData(eventType, tenantId, siteId, itemId);
	}

	public IList<AnalyticsItemData> GetAnalyticsItemsData(int eventType, Guid tenantId, Guid siteId, IList<string> itemIds)
	{
		return AnalyticsServiceApplicationImpl.GetAnalyticsItemsData(eventType, tenantId, siteId, itemIds);
	}

	public AnalyticsItemDataBatch GetGlobalAnalyticsItemDataBatch(int eventType, DateTime since, int batchSize, ContinuationTokenItemData token)
	{
		return AnalyticsServiceApplicationImpl.GetGlobalAnalyticsItemDataBatch(eventType, since, batchSize, token);
	}

	public AnalyticsItemData GetRollupAnalyticsItemData(int eventType, Guid tenantId, Guid siteId, Guid scopeId)
	{
		return AnalyticsServiceApplicationImpl.GetRollupAnalyticsItemData(eventType, tenantId, siteId, scopeId);
	}

	public AnalyticsItemData GetTenantAnalyticsItemData(int eventType, Guid tenantId)
	{
		return AnalyticsServiceApplicationImpl.GetTenantAnalyticsItemData(eventType, tenantId);
	}

	public IList<QueryReportData> GetSearchReport(int reportType, Guid tenantId, Guid siteId, DateTime reportDate, bool bDaily, uint maxRows)
	{
		return AnalyticsServiceApplicationImpl.GetSearchReport(reportType, tenantId, siteId, reportDate, bDaily, maxRows);
	}

	public AnalyticsTenantSettingsData GetRawAnayticsTenantSettings(Guid tenantId)
	{
		return AnalyticsServiceApplicationImpl.GetRawAnayticsTenantSettings(tenantId);
	}

	public void UpsertRawAnalyticsTenantSettings(AnalyticsTenantSettingsData ts)
	{
		AnalyticsServiceApplicationImpl.UpsertRawAnalyticsTenantSettings(ts);
	}

	public void DeleteAnalyticsTenantSettings(Guid tenantId)
	{
		AnalyticsServiceApplicationImpl.DeleteAnalyticsTenantSettings(tenantId);
	}

	public AnalyticsTenantSettingsDataBatch GetRawAnalyticsTenantSettingsBatch(int batchSize, Guid lastTenantId)
	{
		return AnalyticsServiceApplicationImpl.GetRawAnalyticsTenantSettingsBatch(batchSize, lastTenantId);
	}

	public AnalyticsTenantConfig GetAnalyticsTenantConfiguration(Guid tenantId)
	{
		return AnalyticsServiceApplicationImpl.GetAnalyticsTenantConfiguration(tenantId);
	}

	public AnalyticsEventTypeDefinition GetAnalyticsEventTypeDefinition(Guid tenantId, int eventType)
	{
		return AnalyticsServiceApplicationImpl.GetAnalyticsEventTypeDefinition(tenantId, eventType);
	}

	public IList<AnalyticsEventTypeDefinition> GetAnalyticsEventTypeDefinitions(Guid tenantId, AnalyticsEventTypes filter)
	{
		return AnalyticsServiceApplicationImpl.GetAnalyticsEventTypeDefinitions(tenantId, filter);
	}

	public void DeleteAllUsageDataForTenant(Guid tenantId)
	{
		AnalyticsServiceApplicationImpl.DeleteAllUsageDataForTenant(tenantId);
	}

	public void DeleteRecommendationsDataForTenant(Guid tenantId)
	{
		AnalyticsServiceApplicationImpl.DeleteRecommendationsDataForTenant(tenantId);
	}

	public void DeleteStandardEventUsageDataForTenant(Guid tenantId, int eventType)
	{
		AnalyticsServiceApplicationImpl.DeleteStandardEventUsageDataForTenant(tenantId, eventType);
	}

	public void DeleteCustomEventUsageDataForTenant(Guid tenantId, Guid appEventTypeId)
	{
		AnalyticsServiceApplicationImpl.DeleteCustomEventUsageDataForTenant(tenantId, appEventTypeId);
	}

	public void DeleteStandardEventUsageDataForSite(Guid tenantId, Guid siteId, int eventType)
	{
		AnalyticsServiceApplicationImpl.DeleteStandardEventUsageDataForSite(tenantId, siteId, eventType);
	}

	public void DeleteCustomEventUsageDataForSite(Guid tenantId, Guid siteId, Guid appEventTypeId)
	{
		AnalyticsServiceApplicationImpl.DeleteCustomEventUsageDataForSite(tenantId, siteId, appEventTypeId);
	}

	internal override ISPScaleOutDatabaseMapProvider GetMapProvider()
	{
		return new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationMapProvider(this);
	}

	internal override void AttachDatabase(SPScaleOutDatabase database)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1671631u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication.AttachDatabase start");
		SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = database as SearchAnalyticsReportingDatabase;
		if (!(searchAnalyticsReportingDatabase == null))
		{
			try
			{
				AnalyticsReportingDatabaseList.Add(searchAnalyticsReportingDatabase);
				AnalyticsReportingStores.Register(searchAnalyticsReportingDatabase);
				try
				{
					searchAnalyticsReportingDatabase.SynchronizeAccessRules(this);
				}
				catch (SqlException ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2623252u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication.AttachDatabase ({0}). Syncronize SQL access failed. Can be ignored if the DB being attached already has all the required SQL permissions.", database.Name);
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2623253u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication.AttachDatabase Exception: '{0}'. {1}", ex.Message, ex.StackTrace);
				}
				Update();
			}
			catch (Exception ex2)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1671632u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication.AttachDatabase Exception: '{0}'. {1}", ex2.Message, ex2.StackTrace);
				throw;
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1671633u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication.AttachDatabase end");
	}

	internal override void DetachDatabase(SPScaleOutDatabase database)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1671634u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication.DetachDatabase {0} ({1}) start", database.Name, database.Id);
		SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = null;
		foreach (SearchAnalyticsReportingDatabase analyticsReportingDatabase in AnalyticsReportingDatabaseList)
		{
			if (analyticsReportingDatabase.Id == database.Id)
			{
				searchAnalyticsReportingDatabase = analyticsReportingDatabase;
				break;
			}
		}
		if (searchAnalyticsReportingDatabase != null)
		{
			AnalyticsReportingDatabaseList.Remove(searchAnalyticsReportingDatabase);
			try
			{
				SettingsSearchApi.DeleteAnalyticsReportingStore(searchAnalyticsReportingDatabase.Id);
				AnalyticsReportingStores.ForceRefresh();
			}
			catch (KeyNotFoundException ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1671635u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication.DetachDatabase ignoring KeyNotFoundException: {0}.", ex.StackTrace);
			}
			Update();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1671636u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication.DetachDatabase end");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(909383u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Database to detach does not exist in the service application. Database name: {0}, Server: {1}", database.Name, database.NormalizedDataSource);
		throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Analytics_ReportingDatabaseDoesNotExists));
	}

	internal override SPScaleOutDatabase CreateAndProvisionDatabase(SPDatabaseParameters databaseParameters)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(909384u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CreateAndProvisionDatabase {0} start", databaseParameters.Database);
		SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = SearchAnalyticsReportingDatabase.CreateInstance(SPFarm.Local, databaseParameters, SPDatabaseValidation.None);
		if (DoesDatabaseExist(searchAnalyticsReportingDatabase.NormalizedDataSource, searchAnalyticsReportingDatabase.Name))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(909385u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "AnalyticsReportingDatabase already exists {0}, {1}. Deleting the database object.", searchAnalyticsReportingDatabase.Name, searchAnalyticsReportingDatabase.NormalizedDataSource);
			searchAnalyticsReportingDatabase.Delete();
			throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Analytics_ReportingDatabaseExists));
		}
		if (base.DeferUpgradeActions)
		{
			searchAnalyticsReportingDatabase.ShouldDeferUpgradeActions = true;
			searchAnalyticsReportingDatabase.Invalidate();
		}
		bool flag = searchAnalyticsReportingDatabase.Exists && !searchAnalyticsReportingDatabase.IsEmpty();
		if (flag && !base.DeferUpgradeActions)
		{
			searchAnalyticsReportingDatabase.NeedsUpgrade = true;
			if (!SPManager.PeekIsUpgradeRunning())
			{
				SPManager.Instance.RunUpgradeSession(searchAnalyticsReportingDatabase, bRecursive: false);
			}
			else
			{
				searchAnalyticsReportingDatabase.Upgrade();
			}
		}
		searchAnalyticsReportingDatabase.Provision(flag);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(909386u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CreateAndProvisionDatabase end");
		return searchAnalyticsReportingDatabase;
	}

	internal override IList<SPScaleOutDatabase> GetScaleOutDatabases()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(909387u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Analytics, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication (SearchAnalyticsReportingDatabase) GetScaleOutDatabases");
		List<SPScaleOutDatabase> list = new List<SPScaleOutDatabase>();
		foreach (SearchAnalyticsReportingDatabase analyticsReportingDatabase in AnalyticsReportingDatabases)
		{
			if (analyticsReportingDatabase != null)
			{
				list.Add(analyticsReportingDatabase);
			}
		}
		return list;
	}

	private bool DoesDatabaseExist(string dataSource, string databaseName)
	{
		if (string.IsNullOrEmpty(dataSource) || string.IsNullOrEmpty(databaseName))
		{
			return false;
		}
		foreach (SearchAnalyticsReportingDatabase analyticsReportingDatabase in AnalyticsReportingDatabases)
		{
			if (analyticsReportingDatabase != null && string.Compare(analyticsReportingDatabase.NormalizedDataSource, dataSource, StringComparison.OrdinalIgnoreCase) == 0 && string.Compare(analyticsReportingDatabase.Name, databaseName, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	public object GetSetting(string name)
	{
		return Microsoft.Office.Server.Search.Administration.SearchSetting.GetSetting(name, SearchSettings);
	}

	public void UpdateSetting(string name, object value)
	{
		Microsoft.Office.Server.Search.Administration.SearchSetting.UpdateSetting(name, value, SearchSettings);
	}

	public void RestoreDefaultSetting(string name)
	{
		Microsoft.Office.Server.Search.Administration.SearchSetting.RestoreDefaultSetting(name, SearchSettings);
	}

	bool ISearchHealthMonitoringServiceApplication.RecordUIQueryDoneEvent(UIQueryLatencyDataBuffer buffer)
	{
		foreach (AggregatedUIQueryLatencyDataBuffer value in buffer.AggregatedQueryTimings.Values)
		{
			Microsoft.Office.Server.Diagnostics.ULSEvent.eventUIQueryTimingsReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, value.NumQueries, value.TotalQueryTimeMs, value.ExclusiveWebpartTimeMs, value.InclusiveWebpartTimeMs, value.TenantId, value.ApplicationType, value.ResultPageUrl, value.ImsFlow, value.CustomTags);
		}
		foreach (VerboseUIQueryLatencyDataBuffer value2 in buffer.VerboseQueryTimings.Values)
		{
			Microsoft.Office.Server.Diagnostics.ULSEvent.eventUIQueryVerboseTimingsReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, value2.CorrelationId.ToString(), value2.QueryTerms, value2.Url, value2.TotalQueryTimeMs, value2.ExclusiveWebpartTimeMs, value2.InclusiveWebpartTimeMs);
		}
		if (!VerboseQueryMonitoring)
		{
			return VerboseQueryMonitoringOverallComponent();
		}
		return true;
	}

	bool ISearchHealthMonitoringServiceApplication.RecordWebPartQueryDoneEvent(WebPartQueryLatencyDataBuffer buffer)
	{
		foreach (VerboseWebPartQueryLatencyDataBuffer verboseQueryTiming in buffer.VerboseQueryTimings)
		{
			Microsoft.Office.Server.Diagnostics.ULSEvent.eventWebPartQueryTimingsReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, verboseQueryTiming.CorrelationId.ToString(), verboseQueryTiming.WebPartId.ToString(), verboseQueryTiming.WebPartTitle, verboseQueryTiming.ExclusiveWebpartTimeMs, verboseQueryTiming.InclusiveWebpartTimeMs);
		}
		if (!VerboseQueryMonitoring)
		{
			return VerboseQueryMonitoringOverallComponent();
		}
		return true;
	}

	bool ISearchHealthMonitoringServiceApplication.RecordOMQueryDoneEvent(OMQueryLatencyDataBuffer buffer)
	{
		foreach (AggregatedOMQueryLatencyDataBuffer value in buffer.AggregatedQueryTimings.Values)
		{
			Microsoft.Office.Server.Diagnostics.ULSEvent.eventOMQueryTimingsReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, value.NumQueries, value.TotalQueryTimeMs, value.IMSProxyTimeMs, value.QPTimeMs, value.TenantId, value.ApplicationType, value.ResultPageUrl, value.ImsFlow, value.CustomTags);
		}
		foreach (Dictionary<int, AggregatedOMQueryLatencyDataBuffer> value2 in buffer.bucketedQueryTimings.Values)
		{
			foreach (AggregatedOMQueryLatencyDataBuffer value3 in value2.Values)
			{
				Microsoft.Office.Server.Diagnostics.ULSEvent.eventOMQueryBucketTimingsReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, value3.NumQueries, value3.TotalQueryTimeMs, value3.IMSProxyTimeMs, value3.QPTimeMs, value3.TenantId, value3.ApplicationType, value3.ResultPageUrl, value3.ImsFlow, value3.CustomTags);
			}
		}
		foreach (VerboseOMQueryLatencyDataBuffer value4 in buffer.VerboseQueryTimings.Values)
		{
			Microsoft.Office.Server.Diagnostics.ULSEvent.eventOMQueryVerboseTimingsReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, value4.CorrelationId.ToString(), value4.QueryTerms, value4.TotalQueryTimeMs, value4.IMSProxyTimeMs, value4.QPTimeMs, value4.QPMachine, value4.NumHitsRequested);
		}
		if (!VerboseQueryMonitoring)
		{
			return VerboseQueryMonitoringOverallComponent();
		}
		return true;
	}

	private bool VerboseQueryMonitoringOverallComponent()
	{
		bool result = VerboseQueryMonitoring;
		try
		{
			result = (bool)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerbose + "_Overall");
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(906370u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::VerboseQueryMonitoringOverallComponent--Exception: {0}", ex.ToString());
		}
		return result;
	}

	bool ISearchHealthMonitoringServiceApplication.RecordQueryErrorEvent(QueryErrorDataBuffer buffer)
	{
		foreach (VerboseQueryErrorDataBuffer verboseQueryTiming in buffer.VerboseQueryTimings)
		{
			Microsoft.Office.Server.Diagnostics.ULSEvent.eventQueryErrorReceived.Send(buffer.EventTime, base.Id.ToString(), buffer.MachineName, verboseQueryTiming.CorrelationId.ToString(), verboseQueryTiming.Operation, verboseQueryTiming.Exception);
		}
		if (!VerboseQueryMonitoring)
		{
			return (bool)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerbose + "_Overall");
		}
		return true;
	}

	internal static void ReportQueryTags(Guid ssaId, QueryProperties properties, string eventOriginComponent)
	{
		Microsoft.Office.Server.Diagnostics.ULSEvent.eventQueryTags.Send(ssaId.ToString(), properties.CorrelationId.ToString(), properties.CorrelationId.ToString(), properties.PartitionId.ToString(), properties.ClientType, properties.ResultsUrl, "", properties.Id, properties.SourceId.ToString(), properties.QueryTag, eventOriginComponent ?? "OM", string.Empty);
	}

	public QueryHealthMonitoringSettings GetQueryHealthMonitoringSettings(string component)
	{
		QueryHealthMonitoringSettings queryHealthMonitoringSettings = new QueryHealthMonitoringSettings();
		try
		{
			queryHealthMonitoringSettings.LatencyTrendBucketMs = (int)GetSetting("Config:qhm_LatencyTrendBucketMs");
			queryHealthMonitoringSettings.LatencyTrendUseAggregation = (bool)GetSetting("Config:qhm_LatencyTrendUseAggregation");
			bool flag = string.Compare(component, "QueryTags", StringComparison.InvariantCultureIgnoreCase) == 0;
			queryHealthMonitoringSettings.VerboseQueryMonitoring = VerboseQueryMonitoring;
			if (!queryHealthMonitoringSettings.VerboseQueryMonitoring)
			{
				if (flag)
				{
					queryHealthMonitoringSettings.VerboseQueryMonitoring = VerboseQueryMonitoring;
					string[] queryHealthMonitoringConfigurableComponents = TraceDiagnosticsProvider.QueryHealthMonitoringConfigurableComponents;
					foreach (string text in queryHealthMonitoringConfigurableComponents)
					{
						if ((bool)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerbose + "_" + text))
						{
							queryHealthMonitoringSettings.VerboseQueryMonitoring = true;
							break;
						}
					}
				}
				else
				{
					queryHealthMonitoringSettings.VerboseQueryMonitoring = VerboseQueryMonitoring || (bool)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerbose + "_" + component);
				}
			}
			string text2 = (string)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerboseFilterValues);
			if (flag)
			{
				string[] queryHealthMonitoringConfigurableComponents2 = TraceDiagnosticsProvider.QueryHealthMonitoringConfigurableComponents;
				foreach (string text3 in queryHealthMonitoringConfigurableComponents2)
				{
					text2 += ";";
					text2 += (string)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerboseFilterValues + "_" + text3);
				}
			}
			else
			{
				text2 += ";";
				text2 += (string)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerboseFilterValues + "_" + component);
			}
			string[] array = text2.Split(';');
			string[] array2 = array;
			foreach (string text4 in array2)
			{
				if (string.IsNullOrEmpty(text4))
				{
					continue;
				}
				string[] array3 = text4.Split('=');
				if (array3.Length == 2)
				{
					string key = array3[0];
					string text5 = array3[1];
					if (categoryToFilterTypeMap.ContainsKey(key))
					{
						QueryAggregatorFilterType queryAggregatorFilterType = categoryToFilterTypeMap[key];
						string[] verboseFilters;
						string[] array4 = (verboseFilters = queryHealthMonitoringSettings.VerboseFilters);
						nint num = (nint)queryAggregatorFilterType;
						array4[(int)queryAggregatorFilterType] = verboseFilters[num] + text5 + ";";
					}
				}
			}
			queryHealthMonitoringSettings.VerboseLatencyThreshold = (int)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerboseLatencyThresholdMs);
			if (!flag)
			{
				int num2 = (int)GetSetting("Config:" + TraceDiagnosticsProvider.QueryHealthMonitoringVerboseLatencyThresholdMs + "_" + component);
				if (num2 < queryHealthMonitoringSettings.VerboseLatencyThreshold)
				{
					queryHealthMonitoringSettings.VerboseLatencyThreshold = num2;
				}
			}
			queryHealthMonitoringSettings.AggregatedBufferFlushTimeoutMinutes = (int)GetSetting("Config:qhm_AggregationIntervalMinutes");
			queryHealthMonitoringSettings.BufferFlushThreshold = (int)GetSetting("Config:qhm_BufferFlushThreshold");
			string text6 = (string)GetSetting("Config:qhm_AggregationFilters");
			if (!flag)
			{
				text6 += ";";
				text6 += (string)GetSetting("Config:qhm_AggregationFilters_" + component);
			}
			string[] array5 = text6.Split(';');
			string[] array6 = array5;
			foreach (string key2 in array6)
			{
				if (categoryToFilterTypeMap.ContainsKey(key2))
				{
					QueryAggregatorFilterType queryAggregatorFilterType2 = categoryToFilterTypeMap[key2];
					queryHealthMonitoringSettings.AggregatorFilters[(int)queryAggregatorFilterType2] = true;
				}
			}
			queryHealthMonitoringSettings.MaxSizeMb = (int)GetSetting("Config:qhm_MaxSizeMB");
			string text7 = (flag ? "Overall" : component);
			int num3 = (int)GetSetting("Config:qhm_MaxSizeMB_" + text7);
			if (num3 > 0)
			{
				queryHealthMonitoringSettings.MaxSizeMb = num3;
			}
			queryHealthMonitoringSettings.RetentionPeriodDays = (int)GetSetting("Config:qhm_RetentionPeriodDays");
			text7 = (flag ? "Overall" : component);
			int num4 = (int)GetSetting("Config:qhm_RetentionPeriodDays_" + text7);
			if (num4 > 0)
			{
				queryHealthMonitoringSettings.RetentionPeriodDays = num4;
			}
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(906371u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::GetQueryHealthMonitoringSettings--Exception: {0}", ex.ToString());
		}
		return queryHealthMonitoringSettings;
	}

	public Dictionary<string, QueryHealthMonitoringSettings> GetQueryHealthMonitoringSettingsForComponents(string[] components)
	{
		Dictionary<string, QueryHealthMonitoringSettings> dictionary = new Dictionary<string, QueryHealthMonitoringSettings>();
		foreach (string text in components)
		{
			dictionary[text] = GetQueryHealthMonitoringSettings(text);
		}
		return dictionary;
	}

	private static bool IsPeopleSearchSource(ContentSource cs)
	{
		string[] source = new string[4] { "sps3", "sps3s", "sps4", "sps4s" };
		if (cs == null)
		{
			return false;
		}
		foreach (Uri startAddress in cs.StartAddresses)
		{
			if (!source.Contains(startAddress.Scheme))
			{
				return false;
			}
		}
		return true;
	}

	public List<int> GetSharePointContentSources()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478169u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Fetching content source info.");
		Content content = new Content(this);
		List<int> list = new List<int>();
		string text = string.Empty;
		if (content != null)
		{
			ContentSourceCollection contentSources = content.ContentSources;
			if (contentSources != null && contentSources.Count > 0)
			{
				foreach (ContentSource item in contentSources)
				{
					if (item == null)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478170u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Null content source found in the collection for SSA: {0}", base.Name);
					}
					else if (item.Type == ContentSourceType.SharePoint && item.CrawlStatus != CrawlStatus.CrawlingFull && !IsPeopleSearchSource(item))
					{
						list.Add(item.Id);
						text = text + item.Name + " ,";
					}
				}
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478171u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Returning Content sources {0}", text.TrimEnd(','));
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2478172u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Cannot retrieve sources for SSA {0}. Content object is null", base.Name);
		}
		return list;
	}

	public DataTable GetListCrawlInfo(Guid tenantId, string listUrl)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1975263u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, $"Requesting crawl log data for {listUrl}, tenantID: {tenantId}");
		CrawlLog crawlLog = new CrawlLog(this, (tenantId == Guid.Empty) ? ((Guid?)null) : new Guid?(tenantId));
		DataTable allCrawlHistory = new DataTable();
		try
		{
			allCrawlHistory = crawlLog.GetCrawledUrls(getCountOnly: false, 2147483647L, listUrl, isLike: true, -1, -1, -1, DateTime.Now.AddHours(-24.0), DateTime.MaxValue);
		}
		catch (ArgumentException)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2397786u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, $"There are missing arguments while retriving crawl info for {listUrl}, or domain was never crawled");
		}
		DataTable dataTable = new DataTable("GetListCrawlInfo");
		dataTable.Columns.Add(new DataColumn("TimeStamp", typeof(DateTime)));
		dataTable.Columns.Add(new DataColumn("FullScheduleInfo", typeof(string)));
		dataTable.Columns.Add(new DataColumn("IncrementalScheduleInfo", typeof(string)));
		dataTable.Columns.Add(new DataColumn("ContinuousCrawlInterval", typeof(string)));
		dataTable.Columns.Add(new DataColumn("ContinuousCrawlStatus", typeof(string)));
		if (allCrawlHistory.Rows.Count != 0)
		{
			Content content = new Content(Clone() as SearchServiceApplication);
			if (content.ContentSources.Where((ContentSource t) => t.Id == (int)allCrawlHistory.Rows[0]["ContentSourceID"]).Any())
			{
				ContentSource contentSource = content.ContentSources[(int)allCrawlHistory.Rows[0]["ContentSourceID"]];
				DataRow dataRow = dataTable.NewRow();
				dataRow["TimeStamp"] = (from t in allCrawlHistory.AsEnumerable()
					select t.Field<DateTime>("TimeStamp")).Max();
				dataRow["FullScheduleInfo"] = ((contentSource.FullCrawlSchedule == null) ? null : contentSource.FullCrawlSchedule.Description);
				dataRow["IncrementalScheduleInfo"] = ((contentSource.IncrementalCrawlSchedule == null) ? null : contentSource.IncrementalCrawlSchedule.Description);
				dataRow["ContinuousCrawlInterval"] = ((contentSource.GetProperty("ContinuousCrawlInterval") == null || string.IsNullOrEmpty(contentSource.GetProperty("ContinuousCrawlInterval").ToString())) ? GetProperty("ContinuousCrawlInterval") : contentSource.GetProperty("ContinuousCrawlInterval"));
				dataRow["ContinuousCrawlStatus"] = contentSource.ContinuousCrawlStatus.ToString(CultureInfo.InvariantCulture);
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}

	public void RecrawlTenant(Guid tenantId, bool peopleContentOnly = false)
	{
		CrawlLog crawlLog = null;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4575942u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "RecrawlTenant: Requesting recrawl of tenant {0}.", tenantId);
		crawlLog = new CrawlLog(this, tenantId);
		crawlLog.RecrawlTenant(peopleContentOnly);
	}

	public void GetRecrawlProgress(Guid tenantId, DateTime startTime, out long totalCount, out long successesSinceTimeStamp, out long errorsSinceTimeStamp)
	{
		totalCount = 0L;
		successesSinceTimeStamp = 0L;
		errorsSinceTimeStamp = 0L;
		CrawlLog crawlLog = null;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4575943u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "RecrawlTenant: Getting recrawl progress of tenant {0}.", tenantId);
		crawlLog = new CrawlLog(this, tenantId);
		crawlLog.GetRecrawlProgress(startTime, out totalCount, out successesSinceTimeStamp, out errorsSinceTimeStamp);
	}

	public DataTable GetCrawledUrls(Guid? tenantId, bool getCountOnly, long maxRows, string queryString, bool isLike, int contentSourceID, int errorLevel, int errorID, DateTime startDateTime, DateTime endDateTime)
	{
		CrawlLog crawlLog = null;
		if (tenantId.HasValue)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1353939u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "GetCrawledUrls: Requesting crawl log for tenant {0}. Query string is {1} and errorlevel is {2}", tenantId.Value, queryString, errorLevel);
			Microsoft.Office.Server.Search.Administration.SecurityRole securityRole = new Microsoft.Office.Server.Search.Administration.SecurityRole(this, tenantId.Value, Microsoft.Office.Server.Search.Administration.SecurityRole.CrawlLogReadRole);
			SPAcl<Microsoft.Office.Server.Search.Administration.SecurityRoleRights> sPAcl = securityRole.GetSPAcl();
			if (!sPAcl.DoesUserHavePermissions(Microsoft.Office.Server.Search.Administration.SecurityRoleRights.Read))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1353940u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "GetCrawledUrls: Current user does not have permission to access crawl log data for tenant {0}", tenantId.Value);
				throw new UnauthorizedAccessException();
			}
			crawlLog = new CrawlLog(this, tenantId.Value);
		}
		else
		{
			crawlLog = new CrawlLog(this);
		}
		if (crawlLog == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2392462u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "GetCrawedlUrls: CrawlLog instance is unexpectedly null.");
			throw new InvalidOperationException();
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1353941u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "GetCrawedlUrls: Requesting crawl log data");
		return crawlLog.GetCrawledUrls(getCountOnly, maxRows, queryString, isLike, contentSourceID, errorLevel, errorID, startDateTime, endDateTime);
	}

	public List<string> RemoveDocumentsFromSearchResults(Guid tenantID, List<string> urlsToRemove)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1705414u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "RemoveDocumentsFromSearchResults: Requesting removal of {0} documents by tenant {1}", urlsToRemove.Count, tenantID.ToString());
		CrawlLog crawlLog = new CrawlLog(this, tenantID);
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		List<string> list = new List<string>();
		foreach (string item2 in urlsToRemove)
		{
			int? docIDFromDisplayURL = crawlLog.GetDocIDFromDisplayURL(item2);
			if (!docIDFromDisplayURL.HasValue)
			{
				list.Add(item2);
			}
			else
			{
				dictionary.Add(docIDFromDisplayURL.Value, item2);
			}
		}
		List<int> list2 = dictionary.Keys.ToList();
		if (dictionary.Count > 0)
		{
			list2 = crawlLog.RemoveDocumentsFromSearchResults(dictionary.Keys.ToList());
		}
		foreach (int item3 in list2)
		{
			if (!dictionary.ContainsKey(item3))
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1705416u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "RemoveDocumentsFromSearchResults:  Failed to remove docID {0} for tenant {1}.  But did not find this docID in the original list!", item3, tenantID.ToString());
			}
			else
			{
				string item = dictionary[item3];
				list.Add(item);
			}
		}
		return list;
	}

	public List<string> CheckURLsToRemove(Guid tenantID, List<string> urlsToRemove)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2487321u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "CheckURLsToRemove: Checking removal of {0} documents by tenant {1}", urlsToRemove.Count, tenantID.ToString());
		CrawlLog crawlLog = new CrawlLog(this, tenantID);
		List<string> list = new List<string>();
		foreach (string item in urlsToRemove)
		{
			try
			{
				if (!crawlLog.GetDocIDFromDisplayURL(item).HasValue)
				{
					list.Add(item);
				}
			}
			catch (Exception)
			{
				list.Add(item);
			}
		}
		return list;
	}

	public Dictionary<int, string> GetDocIDsToRemove(Guid tenantID, List<string> urlsToRemove)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2487322u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "GetDocIDsToRemove: Checking removal of {0} documents by tenant {1}", urlsToRemove.Count, tenantID.ToString());
		CrawlLog crawlLog = new CrawlLog(this, tenantID);
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		new List<string>();
		foreach (string item in urlsToRemove)
		{
			try
			{
				int? docIDFromDisplayURL = crawlLog.GetDocIDFromDisplayURL(item);
				if (docIDFromDisplayURL.HasValue && !crawlLog.CheckIfItemRemoved(docIDFromDisplayURL.Value))
				{
					dictionary.Add(docIDFromDisplayURL.Value, item);
				}
			}
			catch (Exception)
			{
			}
		}
		return dictionary;
	}

	public List<int> CheckIfItemsRemoved(Guid tenantID, List<int> itemsToRemove)
	{
		CrawlLog crawlLog = new CrawlLog(this, tenantID);
		List<int> list = new List<int>();
		foreach (int item in itemsToRemove)
		{
			if (crawlLog.CheckIfItemRemoved(item))
			{
				list.Add(item);
			}
		}
		return list;
	}

	public void UpdateCrawlLogPrincipal(Guid tenantId, List<string> newUsers, List<string> deletedUsers)
	{
		if ((newUsers == null || newUsers.Count == 0) && (deletedUsers == null || deletedUsers.Count == 0))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148046u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "UpdateCrawlLogPrincipal in SSA: newUsers and deletedUsers is null or empty. Not updating crawllog permissions.");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148047u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "UpdateCrawlLogPrincipal: Updating crawllog read permission for tenant id {0} with {1} new users and {2} deleted users", tenantId, newUsers?.Count ?? 0, deletedUsers?.Count ?? 0);
		Microsoft.Office.Server.Search.Administration.SecurityRole role = new Microsoft.Office.Server.Search.Administration.SecurityRole(this, tenantId, Microsoft.Office.Server.Search.Administration.SecurityRole.CrawlLogReadRole);
		try
		{
			AddAndRemoveCrawlLogPrincipal(role, newUsers, deletedUsers);
		}
		catch (UpdatedConcurrencyException)
		{
			AddAndRemoveCrawlLogPrincipal(role, newUsers, deletedUsers);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148048u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "UpdateCrawlLogReadPermission: Update concurrency exception hit. Retrying...");
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148049u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "UpdateCrawlLogReadPermission: Updating crawllog read permission for tenant id {0} with {1} new users and {2} deleted users", tenantId, newUsers?.Count ?? 0, deletedUsers?.Count ?? 0);
	}

	public List<string> GetCrawlLogPrincipal(Guid tenantId)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148050u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "GetCrawlLogPrincipal: Getting crawllog permission for tenant id {0}", tenantId);
		Microsoft.Office.Server.Search.Administration.SecurityRole securityRole = new Microsoft.Office.Server.Search.Administration.SecurityRole(this, tenantId, Microsoft.Office.Server.Search.Administration.SecurityRole.CrawlLogReadRole);
		List<string> list = new List<string>();
		if (securityRole.DoesRoleExists())
		{
			SPAcl<Microsoft.Office.Server.Search.Administration.SecurityRoleRights> sPAcl = securityRole.GetSPAcl();
			foreach (SPAce<Microsoft.Office.Server.Search.Administration.SecurityRoleRights> item in sPAcl)
			{
				list.Add(item.PrincipalName);
			}
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148051u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "GetCrawlLogPrincipal: {0} users have crawl log read permission for tenant id {1}", list.Count, tenantId);
		return list;
	}

	private static void AddAndRemoveCrawlLogPrincipal(Microsoft.Office.Server.Search.Administration.SecurityRole role, List<string> newUsers, List<string> deletedUsers)
	{
		SPAcl<Microsoft.Office.Server.Search.Administration.SecurityRoleRights> sPAcl = role.GetSPAcl();
		if (newUsers != null && newUsers.Count > 0)
		{
			foreach (string newUser in newUsers)
			{
				sPAcl.Add(newUser.Trim(), Microsoft.Office.Server.Search.Administration.SecurityRoleRights.Read, Microsoft.Office.Server.Search.Administration.SecurityRoleRights.None);
			}
		}
		if (deletedUsers != null && deletedUsers.Count > 0)
		{
			foreach (string deletedUser in deletedUsers)
			{
				sPAcl.Remove(deletedUser.Trim());
			}
		}
		role.Acl = sPAcl;
		role.Update();
	}

	public DiscoveryActionStatus[] InvokeDiscoveryActions(Guid discoveryConsoleId, Guid rawPartitionId, DiscoveryAction[] actions, bool userInitiated)
	{
		try
		{
			return DiscoveryManager.InvokeDiscoveryActions(discoveryConsoleId, rawPartitionId, actions, userInitiated);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151352u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::InvokeDiscoveryActions--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public DiscoverySource[] ValidateSources(Guid discoveryConsoleId, Guid rawPartitionId, string sourceType, string filter, Dictionary<string, string> properties)
	{
		try
		{
			return DiscoveryManager.ValidateSources(discoveryConsoleId, rawPartitionId, sourceType, filter, properties);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151353u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::ValidateSources--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public DiscoveryAction[] GetDiscoveryActions(Guid rawPartitionId)
	{
		try
		{
			return DiscoveryManager.GetDiscoveryActions(rawPartitionId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151600u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::GetDiscoveryActions--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void ReportDiscoveryActionStatus(Guid rawPartitionId, DiscoveryActionStatus[] statuses)
	{
		try
		{
			DiscoveryManager.ReportDiscoveryActionStatus(rawPartitionId, statuses);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151601u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::ReportDiscoveryActionStatus--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public DiscoveryActionStatus[] GetAllStatus(Guid rawPartitionId)
	{
		try
		{
			return DiscoveryManager.GetAllStatus(rawPartitionId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151602u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::GetAllStatus--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void ClearDiscoveryActions(Guid discoveryConsoleId, Guid rawPartitionId, Guid[] actionIds)
	{
		try
		{
			DiscoveryManager.ClearDiscoveryActions(discoveryConsoleId, rawPartitionId, actionIds);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151603u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::ClearDiscoveryActions--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public void ClearOldDiscoveryActions()
	{
		try
		{
			DiscoveryManager.ClearOldDiscoveryActions();
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1836151604u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::ClearOldDiscoveryActions--Exception: {0}", ex.ToString());
			throw;
		}
	}

	public Dictionary<string, long> GetNonIndexableItemStatistics(Guid partitionId, Guid discoveryConsoleId, string[] mailboxes, Dictionary<string, string> federationSettings)
	{
		try
		{
			return DiscoveryManager.GetNonIndexableItemStatistics(partitionId, discoveryConsoleId, mailboxes, federationSettings);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2148052u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "SearchServiceApplication::GetNonIndexableItemStatistics--Exception: {0}", ex.ToString());
			throw;
		}
	}

	private RankingTunerServiceApplication RankingTunerServiceApplicationImpl(SearchObjectOwner owner)
	{
		return new RankingTunerServiceApplication(this, owner);
	}

	public List<RankingModel> GetAllRankingModels(SearchObjectOwner searchObjectOwner, bool includeDrafts)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetAllRankingModels(includeDrafts);
	}

	public TunableRankingModel GetTunableModelDetails(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetTunableModelDetails(modelId);
	}

	public int SetTunableModelDetails(SearchObjectOwner searchObjectOwner, TunableRankingModel trm)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).SetTunableModelDetails(trm);
	}

	public bool IsManuallyTunableModel(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).IsManuallyTunableModel(modelId);
	}

	public int CopyModelForTuning(SearchObjectOwner searchObjectOwner, Guid baseModelId, Guid newModelId, Guid newDraftModelId, Guid sourceId, string newModelName, bool restrictToLinear)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).CopyModelForTuning(baseModelId, newModelId, newDraftModelId, sourceId, newModelName, restrictToLinear);
	}

	public int SaveTuningModel(SearchObjectOwner searchObjectOwner, Guid modelId, Guid draftModelId, string modelName, bool restrictToLinear)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).SaveTuningModel(modelId, draftModelId, modelName, restrictToLinear);
	}

	public int CreateDraftModelForTuning(SearchObjectOwner searchObjectOwner, Guid modelId, Guid newDraftModelId, bool restrictToLinear)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).CreateDraftModelForTuning(modelId, newDraftModelId, restrictToLinear);
	}

	public int DeleteDraftTuningModel(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).DeleteDraftTuningModel(modelId);
	}

	public int BeginTuningSession(SearchObjectOwner searchObjectOwner, Guid draftModelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).BeginTuningSession(draftModelId);
	}

	public bool VerifyTuningSession(SearchObjectOwner searchObjectOwner, Guid draftModelId, int sessionId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).VerifyTuningSession(draftModelId, sessionId);
	}

	public int DeleteTuningModel(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).DeleteTuningModel(modelId);
	}

	public int CreateOrUpdateQuerySet(SearchObjectOwner searchObjectOwner, int querySetId, string querySetName, Guid modelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).CreateOrUpdateQuerySet(querySetId, querySetName, modelId);
	}

	public int DeleteQuerySet(SearchObjectOwner searchObjectOwner, int querySetId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).DeleteQuerySet(querySetId);
	}

	public List<QuerySet> GetAllQuerySets(SearchObjectOwner searchObjectOwner, Guid rankingModelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetAllQuerySets(rankingModelId);
	}

	public List<StaticFeature> TunableStaticFeaturesInDB(SearchObjectOwner searchObjectOwner, bool includeExotic)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).TunableStaticFeaturesInDB(includeExotic);
	}

	public List<DynamicFeature> TunableDynamicFeaturesInDB(SearchObjectOwner searchObjectOwner, bool includeExotic)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).TunableDynamicFeaturesInDB(includeExotic);
	}

	public Dictionary<int, string> PidToFriendlyNameMap(SearchObjectOwner searchObjectOwner)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).PidToFriendlyNameMap();
	}

	public Dictionary<string, int> FriendlyNameToPidMap(SearchObjectOwner searchObjectOwner)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).FriendlyNameToPidMap();
	}

	public List<StaticFeature> TunableStaticFeaturesInModel(SearchObjectOwner searchObjectOwner, Guid modelId, bool restrictToLinear)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).TunableStaticFeaturesInModel(modelId, restrictToLinear);
	}

	public List<DynamicFeature> TunableDynamicFeaturesInModel(SearchObjectOwner searchObjectOwner, Guid modelId, bool restrictToLinear)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).TunableDynamicFeaturesInModel(modelId, restrictToLinear);
	}

	public List<TuningQuery> SampleQueriesForTuning(SearchObjectOwner searchObjectOwner, QuerySetConstructionMethods samplingMethod, int numQueries, Guid sourceId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).SampleQueriesForTuning(samplingMethod, numQueries, sourceId);
	}

	public List<TuningQuery> GetQueriesInQuerySet(SearchObjectOwner searchObjectOwner, int QuerySetId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetQueriesInQuerySet(QuerySetId);
	}

	public int AddQueryToQuerySet(SearchObjectOwner searchObjectOwner, int QuerySetId, string userQuery)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddQueryToQuerySet(QuerySetId, userQuery);
	}

	public int DeleteQueryFromSet(SearchObjectOwner searchObjectOwner, int QuerySetId, string userQuery)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).DeleteQueryFromSet(QuerySetId, userQuery);
	}

	public int AddSingleJudgementForQuery(SearchObjectOwner searchObjectOwner, string userQuery, string Url, short LabelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddSingleJudgementForQuery(userQuery, Url, LabelId);
	}

	public int AddSingleJudgementForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId, int DocId, short LabelId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddSingleJudgementForTuningQuery(QueryId, DocId, LabelId);
	}

	public int AddJudgementsForQuery(SearchObjectOwner searchObjectOwner, TuningQuery queryWithJudgements)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddJudgementsForQuery(queryWithJudgements);
	}

	public int AddTuningDocument(SearchObjectOwner searchObjectOwner, string Url)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddTuningDocument(Url);
	}

	public List<JudgedDocument> GetJudgementsForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetJudgementsForTuningQuery(QueryId);
	}

	public List<JudgedDocument> GetJudgementsForQuery(SearchObjectOwner searchObjectOwner, string query)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetJudgementsForQuery(query);
	}

	public Dictionary<int, double> GetAggregateMetricsForModel(SearchObjectOwner searchObjectOwner, Guid rankingModelId, DisplayMetrics MetricType)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetAggregateMetricsForModel(rankingModelId, MetricType);
	}

	public Dictionary<int, double> GetQueryLevelMetricsForModel(SearchObjectOwner searchObjectOwner, Guid rankingModelId, int QuerySetId, DisplayMetrics MetricType)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetQueryLevelMetricsForModel(rankingModelId, QuerySetId, MetricType);
	}

	public int LogEvaluation(SearchObjectOwner searchObjectOwner, Guid ModelId, int QueryId, DisplayMetrics MetricType, double Value)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).LogEvaluation(ModelId, QueryId, MetricType, Value);
	}

	public int LogEvaluationRun(SearchObjectOwner searchObjectOwner, Guid ModelId, int QuerySetId, DisplayMetrics MetricType, double Value)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).LogEvaluationRun(ModelId, QuerySetId, MetricType, Value);
	}

	public int CreateModel(SearchObjectOwner searchObjectOwner, Guid rankingModelId, Guid modelSource, string modelName, string modelDescription, List<StaticFeature> staticFeatures, List<DynamicFeature> dynamicFeatures, List<double> secondLayerWeights, List<double> secondLayerThresholds, double defaultWeight)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).CreateModel(rankingModelId, modelSource, modelName, modelDescription, staticFeatures, dynamicFeatures, secondLayerWeights, secondLayerThresholds, defaultWeight);
	}

	public Features SetupRequiredTuningFeatures(SearchObjectOwner searchObjectOwner, List<StaticFeature> staticFeatures, List<DynamicFeature> dynamicFeatures)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).SetupRequiredTuningFeatures(staticFeatures, dynamicFeatures);
	}

	public Features GetFeaturesFromDB(SearchObjectOwner searchObjectOwner)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetFeaturesFromDB();
	}

	public Fields GetFieldsFromDB(SearchObjectOwner searchObjectOwner)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetFieldsFromDB();
	}

	public Fields SetupRequiredTuningFields(SearchObjectOwner searchObjectOwner, List<DynamicFeature> dynamicFeatures)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).SetupRequiredTuningFields(dynamicFeatures);
	}

	public int LogFeatureVectorForQDoc(SearchObjectOwner searchObjectOwner, int QueryId, int DocId, string rankLogXML, List<StaticFeature> staticFeaturesBeingExtracted, List<DynamicFeature> dynamicFeaturesBeingExtracted)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).LogFeatureVectorForQDoc(QueryId, DocId, rankLogXML, staticFeaturesBeingExtracted, dynamicFeaturesBeingExtracted);
	}

	public Dictionary<int, double> GetStaticFeaturesForDoc(SearchObjectOwner searchObjectOwner, int DocId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetStaticFeaturesForDoc(DocId);
	}

	public Dictionary<int, double> GetDynamicFeaturesForQDoc(SearchObjectOwner searchObjectOwner, int QueryId, int DocId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetDynamicFeaturesForQDoc(QueryId, DocId);
	}

	public int GetIdForContextKey(SearchObjectOwner searchObjectOwner, string ContextName)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetIdForContextKey(ContextName);
	}

	public int AddContextValueFromIdForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId, int ContextId, string ContextVal)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddContextValueFromIdForTuningQuery(QueryId, ContextId, ContextVal);
	}

	public int AddContextValueFromKeyForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId, string ContextKey, string ContextVal)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddContextValueFromKeyForTuningQuery(QueryId, ContextKey, ContextVal);
	}

	public List<TuningQueryContext> GetContextValuesForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetContextValuesForTuningQuery(QueryId);
	}

	public List<TuningQueryContext> PickContextValuesForQuery(SearchObjectOwner searchObjectOwner, string UserQuery)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).PickContextValuesForQuery(UserQuery);
	}

	public TuningQuery GetTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetTuningQuery(QueryId);
	}

	public JudgedDocument GetTuningDocument(SearchObjectOwner searchObjectOwner, int DocId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).GetTuningDocument(DocId);
	}

	public QuerySet AddSetForClicksOnHeadQueries(SearchObjectOwner searchObjectOwner, Guid rankingModelId, Guid sourceId)
	{
		return RankingTunerServiceApplicationImpl(searchObjectOwner).AddSetForClicksOnHeadQueries(rankingModelId, sourceId);
	}

	public void SetQueryThrottlingLatencyGoal(int goal)
	{
		ThrowIfSPFSKU();
		SetQueryThrottlingLatencyGoal(goal, null);
	}

	public void SetQueryThrottlingLatencyGoal(int goal, Guid? tenantId)
	{
		ThrowIfSPFSKU();
		ThrowIfNotSearchAdmin();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439244u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing query throttling latency goal for tenant '{0}' from '{1}' to '{2}'", tenantId.HasValue ? tenantId.Value.ToString() : SearchObjectOwner.DefaultTenantId.ToString(), GetQueryThrottlingLatencyGoal(tenantId), goal);
		QueryThrottlingDatabaseManager.SetQueryThrottlingLatencyGoal(goal, tenantId);
	}

	public void ResetQueryThrottlingLatencyGoal(Guid tenantId)
	{
		ThrowIfSPFSKU();
		ThrowIfNotSearchAdmin();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439245u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Resetting query throttling latency goal for tenant '{0}' from '{1}' to '{2}'", tenantId.ToString(), GetQueryThrottlingLatencyGoal(tenantId), GetQueryThrottlingLatencyGoal());
		QueryThrottlingDatabaseManager.ResetQueryThrottlingLatencyGoal(tenantId);
	}

	public int GetQueryThrottlingLatencyGoal()
	{
		ThrowIfSPFSKU();
		return GetQueryThrottlingLatencyGoal(null);
	}

	public int GetQueryThrottlingLatencyGoal(Guid? tenantId)
	{
		ThrowIfSPFSKU();
		return QueryThrottlingDatabaseManager.GetQueryThrottlingLatencyGoal(tenantId);
	}

	public void SetQueryThrottlingLatencyMultiplier(QueryThrottlingTier tier, int multiplier)
	{
		ThrowIfSPFSKU();
		SetQueryThrottlingLatencyMultiplier(tier, multiplier, null);
	}

	public void SetQueryThrottlingLatencyMultiplier(QueryThrottlingTier tier, int multiplier, Guid? tenantId)
	{
		ThrowIfSPFSKU();
		ThrowIfNotSearchAdmin();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439246u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing query throttling latency multiper for tenant '{0}' tier '{1}' from '{2}' to '{3}'", tenantId.HasValue ? tenantId.Value.ToString() : SearchObjectOwner.DefaultTenantId.ToString(), tier.ToString(), GetQueryThrottlingLatencyMultiplier(tier, tenantId), multiplier);
		QueryThrottlingDatabaseManager.SetQueryThrottlingLatencyMultiplier(tier, multiplier, tenantId);
	}

	public void ResetQueryThrottlingLatencyMultipliers(Guid tenantId)
	{
		ThrowIfSPFSKU();
		ThrowIfNotSearchAdmin();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439247u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Resetting query throttling latency multipliers for tenant '{0}", tenantId.ToString());
		QueryThrottlingDatabaseManager.ResetQueryThrottlingLatencyMultipliers(tenantId);
	}

	public int GetQueryThrottlingLatencyMultiplier(QueryThrottlingTier tier)
	{
		ThrowIfSPFSKU();
		return GetQueryThrottlingLatencyMultiplier(tier, null);
	}

	public int GetQueryThrottlingLatencyMultiplier(QueryThrottlingTier tier, Guid? tenantId)
	{
		ThrowIfSPFSKU();
		return QueryThrottlingDatabaseManager.GetQueryThrottlingLatencyMultiplier(tier, tenantId);
	}

	public List<Guid> GetQueryThrottlingLatencyOverridenTenants()
	{
		ThrowIfSPFSKU();
		return QueryThrottlingDatabaseManager.GetQueryThrottlingLatencyOverridenTenants();
	}

	public void SetCPUQueryThrottlingThreshold(int threshold)
	{
		ThrowIfSPFSKU();
		ThrowIfNotSearchAdmin();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439248u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing CPU based query throttling threshold from '{0}' to '{1}'", GetCPUQueryThrottlingThreshold(), threshold);
		QueryThrottlingDatabaseManager.SetCPUQueryThrottlingThreshold(threshold);
	}

	public int GetCPUQueryThrottlingThreshold()
	{
		ThrowIfSPFSKU();
		return QueryThrottlingDatabaseManager.GetCPUQueryThrottlingThreshold();
	}

	public void SetLoadBasedQueryThrottlingThreshold(int threshold)
	{
		ThrowIfSPFSKU();
		ThrowIfNotSearchAdmin();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439249u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing load based query throttling threshold from '{0}' to '{1}'", GetLoadBasedQueryThrottlingThreshold(), threshold);
		QueryThrottlingDatabaseManager.SetLoadBasedQueryThrottlingThreshold(threshold);
	}

	public int GetLoadBasedQueryThrottlingThreshold()
	{
		ThrowIfSPFSKU();
		return QueryThrottlingDatabaseManager.GetLoadBasedQueryThrottlingThreshold();
	}

	private void ProvisionThrottlingSettings()
	{
		SetQueryThrottlingLatencyGoal(2);
		foreach (KeyValuePair<QueryThrottlingTier, int> latencyMultiplier in Microsoft.Office.Server.Search.Query.Throttling.QueryThrottlingDefaults.LatencyMultipliers)
		{
			SetQueryThrottlingLatencyMultiplier(latencyMultiplier.Key, latencyMultiplier.Value);
		}
		SetCPUQueryThrottlingThreshold(98);
		SetLoadBasedQueryThrottlingThreshold(50);
	}

	private void ProvisionClientTypeMappings()
	{
		foreach (QueryClientTypeMapping systemQueryClientTypeMapping in Microsoft.Office.Server.Search.Query.QueryClientTypeUtils.SystemQueryClientTypeMappings)
		{
			try
			{
				if (GetClientTypeId(systemQueryClientTypeMapping.ClientType) != systemQueryClientTypeMapping.ClientTypeId)
				{
					AddClientType(systemQueryClientTypeMapping.ClientType, systemQueryClientTypeMapping.ClientTypeId);
					CommitQueryClientTypeMapping(systemQueryClientTypeMapping);
				}
			}
			catch (SearchObjectDuplicateNameException)
			{
			}
		}
	}

	public void AddQueryExclusionRule(string property, string value)
	{
		QueryThrottlingDatabaseManager.AddExclusionRule(property, value);
	}

	public void AddQueryExclusionRule(string property, string exclusionOperator, string value)
	{
		QueryThrottlingDatabaseManager.AddExclusionRule(property, exclusionOperator, value);
	}

	public void AddQueryExclusionRule(string[] properties, string[] exclusionOperators, string[] values)
	{
		QueryThrottlingDatabaseManager.AddExclusionRule(properties, exclusionOperators, values);
	}

	public void RemoveQueryExclusionRule(string property, string value)
	{
		QueryThrottlingDatabaseManager.RemoveExclusionRule(property, value, partialMatch: true);
	}

	public void RemoveQueryExclusionRule(string property, string value, bool partialMatch = true)
	{
		QueryThrottlingDatabaseManager.RemoveExclusionRule(property, value, partialMatch);
	}

	public void RemoveQueryExclusionRule(string property, string exclusionOperator, string value, bool partialMatch = false)
	{
		QueryThrottlingDatabaseManager.RemoveExclusionRule(property, exclusionOperator, value, partialMatch);
	}

	public void RemoveQueryExclusionRule(string[] properties, string[] exclusionOperators, string[] values, bool partialMatch = false)
	{
		QueryThrottlingDatabaseManager.RemoveExclusionRule(properties, exclusionOperators, values, partialMatch);
	}

	public IEnumerable<string> GetQueryExclusionRules()
	{
		return QueryThrottlingDatabaseManager.GetQueryExclusionRules();
	}

	public void ExportQueryConfiguration(SearchObjectOwner owningScope, out SearchQueryConfigurationSettings outPackage)
	{
		PackageManager.ExportQueryConfiguration(owningScope, out outPackage);
	}

	public bool ExportQueryConfigurationChunk(SearchObjectOwner owningScope, out SearchQueryConfigurationSettings outPackage, int chunkNo, int chunkSize)
	{
		return PackageManager.ExportQueryConfigurationChunk(owningScope, out outPackage, chunkNo, chunkSize);
	}

	public void ImportQueryConfiguration(SearchObjectOwner owningScope, SearchQueryConfigurationSettings package, Dictionary<string, string> queryTemplateParameters)
	{
		PackageManager.ImportQueryConfiguration(owningScope, package, queryTemplateParameters);
	}

	public void DeleteQueryConfiguration(SearchObjectOwner owningScope, SearchQueryConfigurationSettings package)
	{
		PackageManager.DeleteQueryConfiguration(owningScope, package);
	}

	public List<Uri> GetCtsEndpointAddresses()
	{
		try
		{
			return Microsoft.Office.Server.Search.Administration.Topology.ContentProcessingTopologyHandler.GetCtsAddresses(this);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4796417u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetCtsEndpointAddresses--Exception: {0}", ex);
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void SubmitDocumentPreviewMetadata(Guid tenantId, Guid documentId, long searchDocumentId, PreviewMetadataInfo previewMetadataInfo)
	{
		if (DisablePreviewMetadataSubmission)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(5285841u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SearchServiceApplication::SubmitDocumentPreviewMetadata--Metadata submission is disabled, bailing out");
		}
		else
		{
			Microsoft.Office.Server.Search.DocumentPreview.DocumentPreviewMetadataSubmitter.SubmitDocumentPreviewMetadata(this, documentId, tenantId, searchDocumentId, previewMetadataInfo);
		}
	}

	public void PreparePushTenant(PushTenantInformation tenantInfo)
	{
		PushTenantHandler.PreparePushTenant(this, tenantInfo);
	}

	public PushTenantInformation GetPushTenantInfo(Guid pushTenantId)
	{
		return PushTenantHandler.GetPushTenantInfo(this, pushTenantId);
	}

	private bool IsValidHostName(string hostname)
	{
		try
		{
			IPHostEntry hostEntry = Dns.GetHostEntry(hostname);
			return hostEntry != null;
		}
		catch (SocketException)
		{
			return false;
		}
	}

	private string GetSearchContentServiceFrontendAddress()
	{
		string stringProperty = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(this, "SearchContentService_ExternalPushEndpoint", "");
		if (!string.IsNullOrEmpty(stringProperty))
		{
			return stringProperty;
		}
		string stringProperty2 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(this, "SearchContentService_Endpoint", "");
		if (string.IsNullOrEmpty(stringProperty2))
		{
			throw new InvalidOperationException("Cannot determine SearchContentService endpoint, endpoint address is not set.");
		}
		Uri uri = new Uri(stringProperty2);
		UriBuilder uriBuilder = new UriBuilder(uri);
		string text = uriBuilder.Host.ToLowerInvariant();
		if (text.Contains("backend"))
		{
			string text2 = text.Replace("backend", "frontendexternal");
			if (!IsValidHostName(text2))
			{
				text2 = text.Replace("backend", "frontend");
				if (!IsValidHostName(text2))
				{
					text2 = text.Replace("backend", "feeding");
					if (!IsValidHostName(text2))
					{
						throw new InvalidOperationException("Cannot determine SearchContentService endpoint from backend URL; transformed hostname is not valid.");
					}
				}
			}
			uriBuilder.Host = text2;
		}
		else
		{
			if ((!text.Contains("feedingservice") && !text.Contains("frontend")) || uriBuilder.Port != 8443)
			{
				throw new InvalidOperationException("Cannot determine SearchContentService endpoint from backend URL, no matching transformation rule.");
			}
			uriBuilder.Port = 443;
		}
		return uriBuilder.ToString();
	}

	public PushTenantServiceInfo GetPushServiceInfo(Guid siteSubscriptionId)
	{
		PushTenantServiceInfo pushTenantServiceInfo = new PushTenantServiceInfo("", siteSubscriptionId.ToString(), GetSearchContentServiceFrontendAddress(), ValidContentEncryptionCertificates(siteSubscriptionId), PushTenantManager.DefaultServiceProperties, DateTime.UtcNow.Add(PushTenantManager.CertificatePollInterval));
		pushTenantServiceInfo.ServiceProperties["SearchContentService_ContentFarmId"] = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(this, "SearchContentService_ContentFarmId", "");
		return pushTenantServiceInfo;
	}

	public List<string> GetEmailDigestRecipients(Guid? tenantId)
	{
		try
		{
			return EmailDigestHandler.GetEmailDigestRecipients(tenantId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7083981u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetEmailDigestRecipients--Exception: {0}", ex);
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void UpdateEmailDigestSentTime(List<string> updatedPeople, Guid? tenantId)
	{
		try
		{
			EmailDigestHandler.UpdateEmailDigestSentTime(updatedPeople, tenantId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7083982u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::UpdateEmailDigestSentTime--Exception: {0}", ex);
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	private Microsoft.Office.Server.Search.Administration.ContentPush.CertificateSynchronizer CreateCertificateSynchronizer()
	{
		Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509KeyStoreFactory keyStoreFactory = new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509KeyStoreFactory(StoreLocation.LocalMachine);
		Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509CertificateFactory certificateFactory = new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509CertificateFactory(GetContentPushEncryptionCertificateMaxAge(), StoreLocation.LocalMachine);
		Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.SqlSessionWrapper sqlSession = new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.SqlSessionWrapper(SearchSettingsStoreSqlSession);
		return new Microsoft.Office.Server.Search.Administration.ContentPush.CertificateSynchronizer(sqlSession, keyStoreFactory, certificateFactory);
	}

	public void SynchronizeContentPushEncryptionCertificates(string farmSecretName, string certificatePassword)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7124244u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Trying to synchronized content push encryption certificates for user '{0}'", GetCurrentUserString());
		Microsoft.Office.Server.Search.Administration.ContentPush.CertificateSynchronizer certificateSynchronizer = CreateCertificateSynchronizer();
		certificateSynchronizer.Synchronize(farmSecretName, GenerateSecureString(certificatePassword));
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6651908u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Synchronized content push encryption certificates for user '{0}'", GetCurrentUserString());
	}

	public void CreateContentPushEncryptionCertificates()
	{
		Guid empty = Guid.Empty;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7124245u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Trying to create content push certificate for tenant '{0}' by user '{1}'.", empty, GetCurrentUserString());
		string text = base.Farm.Properties["FarmLabel"] as string;
		if (string.IsNullOrWhiteSpace(text))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The {0} property is not set on the SPFarm, unable to create certificate.", new object[1] { "FarmLabel" }));
		}
		Microsoft.Office.Server.Search.Administration.ContentPush.CertificateSynchronizer certificateSynchronizer = CreateCertificateSynchronizer();
		certificateSynchronizer.CreateCertificate(empty, text);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6651909u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Created content push certificate for tenant '{0}' in '{1}' by user '{2}'.", empty, text, GetCurrentUserString());
	}

	private int GetContentPushEncryptionCertificateMaxAge()
	{
		int num = DefaultEncryptionCertificateMaxAgeInDays;
		try
		{
			object property = GetProperty(DefaultEncryptionCertificateMaxAgePropertyName);
			num = Convert.ToInt32(property);
		}
		catch (Exception)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6651910u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Content Push encryption certificate max age not set, using fallback value {0}", num);
		}
		return num;
	}

	private SecureString GenerateSecureString(string insecureString)
	{
		SecureString secureString = new SecureString();
		foreach (char c in insecureString)
		{
			secureString.AppendChar(c);
		}
		secureString.MakeReadOnly();
		return secureString;
	}

	public IEnumerable<byte[]> ValidContentEncryptionCertificates(Guid tenantId)
	{
		IEnumerable<byte[]> certificates = null;
		string farmLabel = base.Farm.Properties["FarmLabel"] as string;
		if (string.IsNullOrWhiteSpace(farmLabel))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The {0} property is not set on the SPFarm, unable to retrieve certificates.", new object[1] { "FarmLabel" }));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509KeyStoreFactory keyStoreFactory = new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509KeyStoreFactory(StoreLocation.LocalMachine);
			Microsoft.Office.Server.Search.Administration.ContentPush.CertificateReader certificateReader = new Microsoft.Office.Server.Search.Administration.ContentPush.CertificateReader(keyStoreFactory);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(6673373u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Reading certificates for tenant '{0}' in farm '{1}' with user '{2}'.", tenantId, farmLabel, GetCurrentUserString());
			certificates = certificateReader.ExportCertificates(farmLabel, tenantId);
		});
		return certificates;
	}

	public bool NeedsToSynchronizeContentPushEncryptionCertificates()
	{
		Microsoft.Office.Server.Search.Administration.ContentPush.CertificateSynchronizer certificateSynchronizer = CreateCertificateSynchronizer();
		return certificateSynchronizer.NeedsSynchronization();
	}

	internal static string GetCurrentUserString()
	{
		string arg = string.Empty;
		if (ServiceSecurityContext.Current != null && ServiceSecurityContext.Current.WindowsIdentity != null && ServiceSecurityContext.Current.WindowsIdentity.Name != null)
		{
			arg = ServiceSecurityContext.Current.WindowsIdentity.Name;
		}
		string arg2 = string.Empty;
		if (WindowsIdentity.GetCurrent() != null && WindowsIdentity.GetCurrent().Name != null)
		{
			arg2 = WindowsIdentity.GetCurrent().Name;
		}
		string arg3 = string.Empty;
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName() != null)
		{
			arg3 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName();
		}
		return $"[{arg}][{arg2}][{arg3}]";
	}

	public List<ViralNotificationRecipient> GetViralNotificationRecipients(Guid? tenantId)
	{
		try
		{
			return ViralNotificationHandler.GetViralNotificationRecipients(tenantId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7643978u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::GetViralNotificationRecipients--Exception: {0}", ex);
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}

	public void UpdateViralNotificationSentTime(List<string> updatedPeople, Guid? tenantId)
	{
		try
		{
			ViralNotificationHandler.UpdateViralNotificationSentTime(updatedPeople, tenantId);
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7643979u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceApplication::UpdateViralNotificationSentTime--Exception: {0}", ex);
			Microsoft.Office.Server.Search.Query.ExceptionUtilities.TranslateExceptionToFaultException(ex);
			throw;
		}
	}
}
