using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Flighting.Runtime;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class VariantConfiguration
{
	private static IVariantConfigurationHandler CurrentVariantConfiguration;

	private static object InitializationLock;

	private static bool IsInitializing;

	static VariantConfiguration()
	{
		CurrentVariantConfiguration = null;
		InitializationLock = new object();
		IsInitializing = false;
		try
		{
			EnsureInitialized();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8741342u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} VariantConfiguration static constructor failed. Message:{1}\t StackTrack:{2}", FlightHelper.GetCurrentAppDomain(), ex.Message, ex.StackTrace);
		}
	}

	public static VariantConfigurationSnapshot GetNewSnapshot(params KeyValuePair<string, string>[] context)
	{
		return GetNewSnapshot(null, context);
	}

	public static VariantConfigurationSnapshot GetNewSnapshot(KeyValuePair<string, string>[] context, params KeyValuePair<string, string>[] extraContext)
	{
		try
		{
			EnsureInitialized();
			return CurrentVariantConfiguration.GetNewSnapshot(context, extraContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5911445u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get new snapshot from CurrentVariantConfiguration. Message:{0}\tStackTrack:{1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	public static VariantConfigurationSnapshot GetGlobalSnapshot()
	{
		try
		{
			EnsureInitialized();
			return CurrentVariantConfiguration.GetGlobalSnapshot();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836450u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get global snapshot from CurrentVariantConfiguration. Message:{0}\tStackTrack:{1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	public static VariantConfigurationSnapshot GetDefaultSnapshot(SPContext spContext)
	{
		try
		{
			EnsureInitialized();
			return CurrentVariantConfiguration.GetDefaultSnapshot(spContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836451u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get default snapshot from CurrentVariantConfiguration. Message:{0}\tStackTrack:{1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	public static bool IsExpFeatureToggleEnabled(SPContext spContext, ExpFeatureId featureId)
	{
		return IsExpFeatureToggleEnabled(spContext, featureId, null);
	}

	public static bool IsExpFeatureToggleEnabled(SPContext spContext, ExpFeatureId featureId, KeyValuePair<string, string> extraContext)
	{
		return IsExpFeatureToggleEnabled(spContext, featureId, new KeyValuePair<string, string>[1] { extraContext });
	}

	public static bool IsGlobalExpFeatureToggleEnabled(ExpFeatureId featureId)
	{
		try
		{
			EnsureInitialized();
			VariantConfigurationSnapshot globalSnapshot = GetGlobalSnapshot();
			if (globalSnapshot == null)
			{
				ULS.SendTraceTag(4776136u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Couldn't get snapshot for global context.");
				return false;
			}
			IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(featureId, new KeyValuePair<string, string>[0]);
			if (expFeature == null)
			{
				ULS.SendTraceTag(4776137u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Couldn't get feature toggle. FeatureID: '{0}'", featureId);
				return false;
			}
			ULS.SendTraceTag(4776138u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Got feature toggle. FeatureID: '{0}', Toggle: '{1}'", featureId, expFeature.Enabled);
			return expFeature.Enabled;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5911448u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to check global feature toggle for {0} due to exception. Message: {1}\tStackTrace: {2}", featureId, ex.Message, ex.StackTrace);
		}
		return false;
	}

	public static string GetActiveFlight(SPContext spContext, ExpFeatureId featureId)
	{
		try
		{
			EnsureInitialized();
			IExpFeatureToggle expFeature = GetExpFeature<IExpFeatureToggle>(spContext, featureId, new KeyValuePair<string, string>[0]);
			if (expFeature == null)
			{
				ULS.SendTraceTag(6381762u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get active flight for feature {0} because feature is null", featureId);
				return string.Empty;
			}
			FlightHelper.LogActiveFlight(featureId, expFeature);
			return expFeature.ActiveFlight;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5911447u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get active flight for feature {0} due to exception. Message: {1}\tStackTrace: {2}", featureId, ex.Message, ex.StackTrace);
		}
		return string.Empty;
	}

	public static T GetExpFeature<T>(SPContext spContext, ExpFeatureId featureId, params KeyValuePair<string, string>[] extraContext) where T : class, IExpFeature
	{
		try
		{
			EnsureInitialized();
			return CurrentVariantConfiguration.GetExpFeature<T>(spContext, featureId, extraContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836480u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get expFeature. featureId:{0}\t Message:{1}\tStackTrace:{2}", featureId, ex.Message, ex.StackTrace);
		}
		return null;
	}

	public static KeyValuePair<string, string>[] GetDefaultContext(SPContext spContext)
	{
		try
		{
			EnsureInitialized();
			return FlightContext.GetKeyValuePairs(spContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5911450u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get default context due to exception. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	public static KeyValuePair<string, string>[] GetGlobalContext()
	{
		try
		{
			EnsureInitialized();
			return FlightContext.GetKeyValuePairs();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5911451u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to get global context due to exception. Message: {0}\tStackTrace:{1}", ex.Message, ex.StackTrace);
		}
		return null;
	}

	internal static bool Refresh()
	{
		try
		{
			return CurrentVariantConfiguration.Refresh();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5838340u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Exception to refresh variant configuration. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
		return false;
	}

	private static void EnsureInitialized()
	{
		if (CurrentVariantConfiguration != null)
		{
			return;
		}
		lock (InitializationLock)
		{
			if (CurrentVariantConfiguration != null)
			{
				return;
			}
			if (IsInitializing)
			{
				ULS.SendTraceTag(8722396u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} Flighting initialization is already in progress, return directly to avoid infinite recurrsion. StackTrace: {1}", FlightHelper.GetCurrentAppDomain(), new StackTrace(fNeedFileInfo: true).ToString());
				return;
			}
			try
			{
				ULS.SendTraceTag(8722397u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} Flighting initialization started", FlightHelper.GetCurrentAppDomain());
				IsInitializing = true;
				SPFarm local = SPFarm.Local;
				if (local == null)
				{
					ULS.SendTraceTag(6836449u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} SPFarm is NULL", FlightHelper.GetCurrentAppDomain());
					throw new ArgumentNullException("SPFarm");
				}
				ULS.SendTraceTag(6836448u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} EnableFlighting is not set, use flighting OnPrem", FlightHelper.GetCurrentAppDomain());
				CurrentVariantConfiguration = VariantConfigurationOnPrem.Instance;
				ULS.SendTraceTag(8722398u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "{0} Flighting initialization finished successfully", FlightHelper.GetCurrentAppDomain());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8722399u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "{0} Flighiting initialization failed. Message:{1}\t StackTrack:{2}", FlightHelper.GetCurrentAppDomain(), ex.Message, ex.StackTrace);
				CurrentVariantConfiguration = null;
				throw;
			}
			finally
			{
				IsInitializing = false;
			}
		}
	}

	private static bool IsExpFeatureToggleEnabled(SPContext spContext, ExpFeatureId featureId, KeyValuePair<string, string>[] extraContext)
	{
		try
		{
			EnsureInitialized();
			return CurrentVariantConfiguration.IsExpFeatureToggleEnabled(spContext, featureId, extraContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6836481u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Failed to run IsExpFeatureToggleEnabaled. featureId:{0}\t Message:{1}\t StackTrack:{2}", featureId, ex.Message, ex.StackTrace);
		}
		return false;
	}
}
