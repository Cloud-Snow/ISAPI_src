using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.Search.Platform.Parallax;
using Microsoft.Search.Platform.Parallax.DataLoad;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Flighting.Runtime;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class VariantConfigurationOnline : IVariantConfigurationHandler
{
	private const int SecondsToRefresh = 30;

	private static VariantConfigurationOnline _instance = null;

	private static object instanceLock = new object();

	private VariantObjectStoreContainer Container;

	private long HighestGlobalVersionRead = -2147483648L;

	private static object RefreshLock = new object();

	private ExpFeaturesLoader StaticFeatureLoader;

	private ReloadableDataLoader RuntimeFlightReloader;

	private volatile VariantConfigurationSnapshot GlobalSnapshot;

	private Thread RefreshThread;

	public static VariantConfigurationOnline Instance
	{
		get
		{
			if (_instance == null)
			{
				lock (instanceLock)
				{
					if (_instance == null)
					{
						_instance = new VariantConfigurationOnline();
					}
				}
			}
			return _instance;
		}
	}

	private VariantConfigurationOnline()
	{
		ULS.SendTraceTag(6836482u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "{0} Initializing VariantConfigurationOnline", FlightHelper.GetCurrentAppDomain());
		Container = VariantObjectStoreContainerFactory.Default.Create();
		StaticFeatureLoader = new ExpFeaturesLoader();
		Container.RegisterDataLoader(StaticFeatureLoader);
		FeatureFlightMap.Initialize(Container);
		PrecalculatedStatusDict.Initialize(Container);
		RuntimeFlightReloader = new FlightReloader(Container);
		Container.RegisterDataLoader(RuntimeFlightReloader);
		GlobalSnapshot = GetNewGlobalSnapshot();
		Refresh();
		RefreshThread = new Thread(RefreshWorker);
		RefreshThread.Name = "RuntimeFlightReloader";
		RefreshThread.IsBackground = true;
		RefreshThread.Start();
	}

	private void RefreshWorker()
	{
		while (true)
		{
			try
			{
				while (true)
				{
					Thread.Sleep(30000);
					RefreshUnsafe();
				}
			}
			catch (ThreadAbortException)
			{
				throw;
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(6836483u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: {0} Failed to refresh variant configuration snapshot in refresh worker due to exception. Message: {1}\tStackTrace: {2}", FlightHelper.GetCurrentAppDomain(), ex3.Message, ex3.StackTrace);
			}
		}
	}

	public VariantConfigurationSnapshot GetNewSnapshot(KeyValuePair<string, string>[] context, params KeyValuePair<string, string>[] extraContext)
	{
		try
		{
			ULS.SendTraceTag(6845274u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Online: {0} Getting new snapshot", FlightHelper.GetCurrentAppDomain());
			context = FlightContext.GetMergedContextWithAnyLanguage(context, extraContext);
			VariantObjectStore currentSnapshot = Container.GetCurrentSnapshot();
			return new VariantConfigurationSnapshotOnline(currentSnapshot, context);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836484u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get new snapshot due to exception. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	public VariantConfigurationSnapshot GetGlobalSnapshot()
	{
		return GlobalSnapshot;
	}

	public VariantConfigurationSnapshot GetDefaultSnapshot(SPContext spContext)
	{
		try
		{
			ULS.SendTraceTag(6845275u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Online: {0} Getting default snapshot", FlightHelper.GetCurrentAppDomain());
			if (spContext == null)
			{
				throw new ArgumentNullException("spContext");
			}
			if (spContext.Web == null || !spContext.Web.PublicPropertiesInited)
			{
				ULS.SendTraceTag(6836486u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "SPContext is not fully initialized, cannot create default snapshot.");
				throw new ArgumentException("SPContext is not fully initialized, cannot create default snapshot.");
			}
			HttpContext httpRequestContext = spContext.HttpRequestContext;
			string key = "VCSNAPSHOT";
			if (!FlightContext.IsThreadCultureSet())
			{
				key = "VCNOCULTURESNAPSHOT";
				ULS.SendTraceTag(6845276u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Thread UI culture is not set when snapshot is created. Only UILanguage=any will work until thread culture is set.");
			}
			VariantConfigurationSnapshot variantConfigurationSnapshot = null;
			if (httpRequestContext != null && httpRequestContext.Items.Contains(key))
			{
				variantConfigurationSnapshot = (VariantConfigurationSnapshot)httpRequestContext.Items[key];
				ULS.SendTraceTag(6845277u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Snapshot retrieved from HttpContext items cache");
			}
			else
			{
				KeyValuePair<string, string>[] keyValuePairs = FlightContext.GetKeyValuePairs(spContext);
				variantConfigurationSnapshot = GetNewSnapshot(keyValuePairs);
				if (httpRequestContext != null)
				{
					httpRequestContext.Items[key] = variantConfigurationSnapshot;
					ULS.SendTraceTag(6845278u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Snapshot added to HttpContext items cache");
				}
			}
			return variantConfigurationSnapshot;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836488u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get default snapshot due to exception. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	public bool IsExpFeatureToggleEnabled(SPContext spContext, ExpFeatureId featureId, KeyValuePair<string, string>[] extraContext)
	{
		try
		{
			IExpFeatureToggle expFeature = GetExpFeature<IExpFeatureToggle>(spContext, featureId, extraContext);
			if (expFeature == null)
			{
				ULS.SendTraceTag(6836489u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "Online: Failed to get feature {0} state because feature is null", featureId);
				return false;
			}
			return expFeature.Enabled;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836490u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get feature {0} state due to exception. Message: {1}\tStackTrace: {2}", featureId, ex.Message, ex.StackTrace);
		}
		return false;
	}

	public T GetExpFeature<T>(SPContext spContext, ExpFeatureId featureId, params KeyValuePair<string, string>[] extraContext) where T : class, IExpFeature
	{
		try
		{
			VariantConfigurationSnapshot defaultSnapshot = GetDefaultSnapshot(spContext);
			if (defaultSnapshot == null)
			{
				ULS.SendTraceTag(6845279u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get feature {0} because snapshot is null", featureId);
				return null;
			}
			return defaultSnapshot.GetExpFeature<T>(featureId, extraContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836491u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: Failed to get feature {0} due to exception. Message: {1}\tStackTrace: {2}", featureId, ex.Message, ex.StackTrace);
		}
		return null;
	}

	public bool Refresh()
	{
		try
		{
			RefreshUnsafe();
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836492u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Online: {0} Failed to refresh variant configuration snapshot due to exception. Message: {1}\tStackTrace: {2}", FlightHelper.GetCurrentAppDomain(), ex.Message, ex.StackTrace);
		}
		return false;
	}

	private VariantConfigurationSnapshot GetNewGlobalSnapshot()
	{
		ULS.SendTraceTag(6836493u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Online: {0} Getting new global snapshot", FlightHelper.GetCurrentAppDomain());
		KeyValuePair<string, string>[] keyValuePairs = FlightContext.GetKeyValuePairs();
		return GetNewSnapshot(keyValuePairs);
	}

	private void RefreshUnsafe()
	{
		lock (RefreshLock)
		{
			string name = $"Online: {FlightHelper.GetCurrentAppDomain()} Flighting RefreshUnsafe Scope";
			using (new SPTaskUsageMonitoredScope(null, name))
			{
				long highestGlobalVersion = SPFlightGlobalVersion.GetHighestGlobalVersion();
				ULS.SendTraceTag(6845280u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} HighestGlobalVersionRead = {1}, highestGlobalVersionInDb = {2}", FlightHelper.GetCurrentAppDomain(), HighestGlobalVersionRead, highestGlobalVersion);
				if (highestGlobalVersion == -1 || HighestGlobalVersionRead < highestGlobalVersion)
				{
					RuntimeFlightReloader.Reload();
					GlobalSnapshot = GetNewGlobalSnapshot();
					HighestGlobalVersionRead = highestGlobalVersion;
					ULS.SendTraceTag(6836495u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} Flights up to global version {1} are read into memory.", FlightHelper.GetCurrentAppDomain(), HighestGlobalVersionRead);
				}
				else
				{
					ULS.SendTraceTag(6836496u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "{0} Flights are not refreshed because there is no new version.", FlightHelper.GetCurrentAppDomain());
				}
			}
		}
	}
}
