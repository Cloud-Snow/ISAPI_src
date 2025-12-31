using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Security.Principal;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.REST;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Search.Analytics;

[ClientCallableType(Name = "SignalStore", ServerTypeId = "{F168C810-83CB-42AB-97B7-F9ED636AE8CE}", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
public class SignalApi
{
	private static readonly List<string> TrustedAppIds = new List<string> { "00000002-0000-0ff1-ce00-000000000000", "00000003-0000-0ff1-ce00-000000000000", "00000005-0000-0ff1-ce00-000000000000" };

	internal static readonly HashSet<string> ActionTypesToResetUserTimeToServerTime = new HashSet<string> { "Tag", "Follow" };

	internal static readonly InsertionPoint SignalApiInsertionPoint = InsertionPoint.ExternalFrontEnd;

	internal IInsertedSignalsLogSessionFactory LogSessionFactory;

	[ClientCallable]
	public SignalApi()
		: this(new InsertedSignalsLogSessionFactory(SignalApiInsertionPoint, new InsertedSignalsSlapiLogger()))
	{
		ULS.SendTraceTag(3675211u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "SignalApi constructed");
	}

	internal SignalApi(IInsertedSignalsLogSessionFactory factory)
	{
		if (factory == null)
		{
			throw new ArgumentException("LogSession factory is not set");
		}
		LogSessionFactory = factory;
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.RESTful, Name = "signals")]
	public void RestfulPut(AnalyticsSignal[] signals)
	{
		if (!SearchAdminUtils.IsSpo())
		{
			ULS.SendTraceTag(7902991u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Verbose, "OnPrem deployment. Restrict access to SignalAPI.");
			throw new SearchServiceException(HttpStatusCode.NotImplemented);
		}
		InsertedSignalsLogSession insertedSignalsLogSession = LogSessionFactory.CreateLogSession(signals);
		try
		{
			if (signals == null || signals.Length == 0)
			{
				ULS.SendTraceTag(3675213u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Verbose, "No signals specified");
			}
			else
			{
				SendAnalyticsSignals(signals);
			}
		}
		catch (Exception ex)
		{
			insertedSignalsLogSession.ReadException(ex);
			Exception ex2;
			if (ex.Message.Contains("{B9B1C366-ADE3-44CE-BBE8-D5DECDE0C337}"))
			{
				string message = ex.Message.Replace("{B9B1C366-ADE3-44CE-BBE8-D5DECDE0C337}", string.Empty);
				ex2 = new ArgumentException(message);
			}
			else
			{
				ex2 = ((ex is NotImplementedException || ex is ClientServiceException) ? ex : new Exception(StringResourceManager.GetString(LocStringId.SignalStoreUnableToPersistSignals)));
			}
			ULS.SendTraceTag(3675216u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Monitorable, "Failed to put analytics signal(s): {0}", ex);
			throw ex2;
		}
		finally
		{
			insertedSignalsLogSession.Log();
		}
	}

	internal virtual SignalStoreResult SendAnalyticsSignals(AnalyticsSignal[] signals)
	{
		bool isAppOnlyRequest = false;
		bool isTrustedAppRequest = false;
		IsAppOnlyRequest(ref isAppOnlyRequest, ref isTrustedAppRequest);
		bool shouldElevate = isAppOnlyRequest && isTrustedAppRequest;
		SPContext sPContext = GetSPContext();
		string userId = GetUserId();
		Guid tenantId = GetTenantId(sPContext);
		SPServiceContext spServiceContext = GetSpServiceContext();
		foreach (AnalyticsSignal signal in signals)
		{
			ProcessSignal(signal, tenantId, userId, isTrustedAppRequest);
		}
		return SendAnalyticsSignalThroughProxy(spServiceContext, sPContext, signals, shouldElevate);
	}

	private static SPServiceContext GetSpServiceContext()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			ULS.SendTraceTag(3675215u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "SPServiceContext.Current is null");
			throw new NullReferenceException("SPServiceContext.Current");
		}
		return current;
	}

	private static void IsAppOnlyRequest(ref bool isAppOnlyRequest, ref bool isTrustedAppRequest)
	{
		SPAppRequestContext current = SPAppRequestContext.Current;
		if (current != null)
		{
			isAppOnlyRequest = current.IsAppOnlyRequest;
			isTrustedAppRequest = TrustedAppIds.Contains(current.ClientId, StringComparer.OrdinalIgnoreCase) && current.AppPrincipalIdentityProvider == SPAppPrincipalIdentityProvider.External;
			if (!isTrustedAppRequest)
			{
				ULS.SendTraceTag(4994339u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "App Id {0} is not trusted", current.ClientId);
				ClientServiceException ex = new ClientServiceException();
				ex.ErrorInformation = new ErrorInformation
				{
					HttpStatusCode = HttpStatusCode.Forbidden
				};
				throw ex;
			}
		}
	}

	private static Guid GetTenantId(SPContext spContext)
	{
		SPSiteSubscription siteSubscription = spContext.SiteSubscription;
		return (siteSubscription != null) ? ((Guid)siteSubscription.Id) : Guid.Empty;
	}

	private static string GetUserId()
	{
		string currentThreadUserLogin = GetCurrentThreadUserLogin();
		if (currentThreadUserLogin == null)
		{
			ULS.SendTraceTag(3675214u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "User is not authenticated");
			throw new NullReferenceException("UserId");
		}
		return currentThreadUserLogin;
	}

	private static SPContext GetSPContext()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			ULS.SendTraceTag(3675212u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "SPContext.Current is null");
			throw new NullReferenceException("SPContext.Current");
		}
		return current;
	}

	private static SearchServiceApplicationProxy GetDefaultProxy(SPServiceContext serviceContext)
	{
		SearchServiceApplicationProxy searchServiceApplicationProxy = serviceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		if (searchServiceApplicationProxy == null)
		{
			ULS.SendTraceTag(3675217u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "Default SearchServiceApplicationProxy not available");
			throw new NullReferenceException("SearchServiceApplicationProxy");
		}
		return searchServiceApplicationProxy;
	}

	private SignalStoreResult SendAnalyticsSignalThroughProxy(SPServiceContext serviceContext, SPContext spContext, AnalyticsSignal[] signals, bool shouldElevate)
	{
		SearchServiceApplicationProxy proxy = GetDefaultProxy(serviceContext);
		SignalStoreResult signalStoreResult = null;
		try
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(3675218u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "Adding {0} signals through ssa proxy: {1}", signals.Length, proxy.Name);
			}
			if (shouldElevate)
			{
				SPSecurity.CodeToRunElevated secureCode = delegate
				{
					proxy.SendAnalyticsSignals(signals);
				};
				SPSecurity.RunWithElevatedPrivileges(secureCode);
			}
			else
			{
				proxy.SendAnalyticsSignals(signals);
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(3675219u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "Successfully added {0} signals through ssa proxy: {1}", signals.Length, proxy.Name);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3675220u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Monitorable, "Error sending batch of {0} signals through ssa proxy {1}, exception: {2}", signals.Length, proxy.Name, ex);
			throw;
		}
		return signalStoreResult ?? new SignalStoreResult();
	}

	private void ProcessSignal(AnalyticsSignal signal, Guid tenantId, string userId, bool isTrustedAppRequest)
	{
		if (signal.Actor == null)
		{
			signal.Actor = new AnalyticsActor();
		}
		if (!isTrustedAppRequest)
		{
			signal.Actor.Id = userId;
		}
		if (string.IsNullOrWhiteSpace(signal.Actor.Id))
		{
			signal.Actor.Id = userId;
		}
		signal.Actor.TenantId = tenantId;
		if (signal.Action != null && ActionTypesToResetUserTimeToServerTime.Contains(signal.Action.ActionType))
		{
			signal.Action.UserTime = DateTime.UtcNow;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx))
		{
			ULS.SendTraceTag(3675221u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.VerboseEx, "Adding signal: <name>{0}</name>", signal);
		}
	}

	internal static string GetCurrentThreadUserLogin()
	{
		if (Thread.CurrentPrincipal != null)
		{
			IIdentity identity = Thread.CurrentPrincipal.Identity;
			if (identity.IsAuthenticated)
			{
				if (identity is IClaimsIdentity identity2)
				{
					return SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(identity2);
				}
				return identity.Name;
			}
		}
		return null;
	}
}
