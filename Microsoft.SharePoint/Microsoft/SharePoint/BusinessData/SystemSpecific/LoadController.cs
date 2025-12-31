using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class LoadController : MarshalByRefObject, ILoadController, IDisposable
{
	private const int LockTimeout = 300000;

	private IDictionary<ThrottleScope, ThrottleScopeRule> throttlingRules;

	private Guid id;

	private int connections;

	private ReaderWriterLock rwLock = new ReaderWriterLock();

	private IThrottlingRulesProvider provider;

	private Timer rulesFreshnessTimer;

	private bool disposed;

	private SafetyNetStruct[] lastRefresh;

	internal Guid Id => id;

	internal int ConnectionCount => connections;

	internal LoadController(BdcServiceApplicationProxy proxy)
	{
		if (proxy == null)
		{
			throw new ArgumentException("proxy");
		}
		ULS.SendTraceTag(1651651699u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Setting BdcServiceApplicationProxy for SafetyNet : {0}", proxy.Name);
		id = proxy.Id;
		Initialize(new SharePointThrottlingRulesProvider(proxy));
	}

	internal LoadController(PersistedLoadControllerThrottleData throttleData)
	{
		if (throttleData == null)
		{
			throw new ArgumentException("throttleData");
		}
		ULS.SendTraceTag(1668952121u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Setting PersistedLoadControllerThrottleData for SafetyNet");
		id = throttleData.Id;
		Initialize(throttleData);
	}

	~LoadController()
	{
		Dispose(disposing: false);
	}

	public bool ContainsThrottleRule(ThrottleScope throttleScope, ThrottleType throttleType)
	{
		rwLock.AcquireReaderLock(300000);
		try
		{
			return throttlingRules.ContainsKey(throttleScope) && throttlingRules[throttleScope].ThrottleTypes.Contains(throttleType);
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}

	public bool IsThrottleRuleEnabled(ThrottleScope throttleScope, ThrottleType throttleType)
	{
		rwLock.AcquireReaderLock(300000);
		try
		{
			if (!throttlingRules.ContainsKey(throttleScope))
			{
				return false;
			}
			return throttlingRules[throttleScope].IsEnabled(Id, throttleType);
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}

	public int GetThrottleRuleDefault(ThrottleScope throttleScope, ThrottleType throttleType)
	{
		rwLock.AcquireReaderLock(300000);
		try
		{
			if (throttlingRules.ContainsKey(throttleScope) && throttlingRules[throttleScope].ThrottleTypes.Contains(throttleType))
			{
				ThrottleScopeRule throttleScopeRule = throttlingRules[throttleScope];
				return throttleScopeRule.GetConfigValues(Id, throttleType).Default;
			}
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SafetyNet_ThrottleRuleDoesNotExist"), new object[2] { throttleScope, throttleType }));
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}

	public int GetThrottleRuleMax(ThrottleScope throttleScope, ThrottleType throttleType)
	{
		rwLock.AcquireReaderLock(300000);
		try
		{
			if (throttlingRules.ContainsKey(throttleScope) && throttlingRules[throttleScope].ThrottleTypes.Contains(throttleType))
			{
				ThrottleScopeRule throttleScopeRule = throttlingRules[throttleScope];
				return throttleScopeRule.GetConfigValues(Id, throttleType).Max;
			}
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SafetyNet_ThrottleRuleDoesNotExist"), new object[2] { throttleScope, throttleType }));
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}

	public void OverrideThrottleRuleDefault(ThrottleScope throttleScope, ThrottleType throttleType, int defaultValue)
	{
		if (defaultValue < 0)
		{
			throw new ArgumentException("defaultValue");
		}
		rwLock.AcquireReaderLock(300000);
		try
		{
			if (!throttlingRules.ContainsKey(throttleScope) || !throttlingRules[throttleScope].ThrottleTypes.Contains(throttleType))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SafetyNet_ThrottleRuleDoesNotExist"), new object[2] { throttleScope, throttleType }));
			}
			LockCookie lockCookie = rwLock.UpgradeToWriterLock(300000);
			try
			{
				ThrottleScopeRule throttleScopeRule = throttlingRules[throttleScope];
				if (defaultValue > throttleScopeRule.GetConfigValues(Id, throttleType).Max)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SafetyNet_ThrottleRuleOverrideValueNotAllowed"), new object[3]
					{
						throttleScope,
						throttleType,
						throttleScopeRule.GetConfigValues(Id, throttleType).Max
					}));
				}
				ULS.SendTraceTag(1651651700u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Overriding throttle level for SystemType : {0}, ThrottleLevel : {1}, Override default : {2}", throttleScope, throttleType, defaultValue);
				throttleScopeRule.SetDefaultLimit(Id, throttleType, defaultValue);
			}
			finally
			{
				rwLock.DowngradeFromWriterLock(ref lockCookie);
			}
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}

	public void Stop()
	{
		if (rulesFreshnessTimer != null)
		{
			ULS.SendTraceTag(1701142841u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Disposing throttling rules freshness timer.");
			rulesFreshnessTimer.Dispose();
		}
	}

	internal static ILoadController GetLoadController(ILobSystemInstance lobSystemInstance)
	{
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		return lobSystemInstance.GetLobSystem().Catalog.GetLoadController();
	}

	internal void DeleteThrottleRule(ThrottleScope throttleScope, ThrottleType throttleType)
	{
		if (!BdcAccessControlList.IsFarmAdministrator(SPFarm.Local, allowContentApplicationAccess: false))
		{
			throw new AccessDeniedException(ExceptionHelper.Instance.GetLocalizedMessage(StandardExceptionMessageTags.AccessDeniedException));
		}
		if (throttlingRules.ContainsKey(throttleScope))
		{
			ThrottleScopeRule throttleScopeRule = throttlingRules[throttleScope];
			throttleScopeRule.RemoveRule(Id, throttleType);
			if (throttleScopeRule.ThrottleTypes.Count == 0)
			{
				throttlingRules.Remove(throttleScope);
			}
		}
		ULS.SendTraceTag(1651651703u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Removing Throttle rule for ThrottleScope : {0}, ThrottleType : {1}.", throttleScope, throttleType);
		SafetyNetStruct safetyNetStruct = new SafetyNetStruct(throttleScope, throttleType, 0, 0, enabled: false, Id);
		provider.RemoveThrottlingRule(safetyNetStruct);
	}

	internal void SetThrottleRuleConfigValues(ThrottleScope throttleScope, ThrottleType throttleType, ThrottleConfigValues configValues)
	{
		if (!BdcAccessControlList.IsFarmAdministrator(SPFarm.Local, allowContentApplicationAccess: false))
		{
			throw new AccessDeniedException(ExceptionHelper.Instance.GetLocalizedMessage(StandardExceptionMessageTags.AccessDeniedException));
		}
		if (configValues.Max < 0 || configValues.Default < 0 || configValues.Max < configValues.Default)
		{
			throw new ArgumentException("configValues");
		}
		ThrottleScopeRule throttleScopeRule = null;
		if (!throttlingRules.ContainsKey(throttleScope))
		{
			throttleScopeRule = new ThrottleScopeRule();
			throttlingRules[throttleScope] = throttleScopeRule;
		}
		else
		{
			throttleScopeRule = throttlingRules[throttleScope];
		}
		throttleScopeRule.AddRule(Id, throttleType, configValues);
		ULS.SendTraceTag(1651651704u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Setting Throttle Limit, ThrottleScope : {0}, ThrottleType : {1}, MaxLimit : {2}, DefaultLimit : {3}, Enabled : {4}", throttleScope, throttleType, configValues.Max, configValues.Default, configValues.Enabled);
		SafetyNetStruct safetyNetStruct = new SafetyNetStruct(throttleScope, throttleType, configValues.Max, configValues.Default, configValues.Enabled, Id);
		provider.AddThrottlingRule(safetyNetStruct);
	}

	internal ThrottleConfigValues GetThrottleRuleConfigValues(ThrottleScope throttleScope, ThrottleType throttleType)
	{
		if (!throttlingRules.ContainsKey(throttleScope))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SafetyNet_ThrottleRuleDoesNotExist"), new object[2] { throttleScope, throttleType }));
		}
		ThrottleScopeRule throttleScopeRule = throttlingRules[throttleScope];
		if (!throttleScopeRule.ThrottleTypes.Contains(throttleType))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_SafetyNet_ThrottleRuleDoesNotExist"), new object[2] { throttleScope, throttleType }));
		}
		return throttleScopeRule.GetConfigValues(Id, throttleType);
	}

	internal void IncrementConnectionCounter()
	{
		if (IsThrottleRuleEnabled(ThrottleScope.Global, ThrottleType.Connections))
		{
			int throttleRuleDefault = GetThrottleRuleDefault(ThrottleScope.Global, ThrottleType.Connections);
			if (connections >= throttleRuleDefault)
			{
				ULS.SendTraceTag(1651651705u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Throttling, maximum allowed connections {0} has been reached.", throttleRuleDefault);
				throw new BdcException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ThrottlingConnections"), new object[1] { throttleRuleDefault }));
			}
			Interlocked.Increment(ref connections);
		}
	}

	internal void DecrementConnectionCounter()
	{
		if (IsThrottleRuleEnabled(ThrottleScope.Global, ThrottleType.Connections))
		{
			Interlocked.Decrement(ref connections);
		}
	}

	private void Initialize(IThrottlingRulesProvider rulesProvider)
	{
		provider = rulesProvider;
		throttlingRules = new Dictionary<ThrottleScope, ThrottleScopeRule>(5);
		ULS.SendTraceTag(1651651701u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Initializing ThrottlingRules for SafetyNet.");
		RefreshThrottlingRules(null);
		rulesFreshnessTimer = new Timer(RefreshThrottlingRules, null, 60000, 60000);
	}

	private void RefreshThrottlingRules(object stateInfo)
	{
		SPObjectStatus status = SPFarm.Local.Status;
		if (status != SPObjectStatus.Online && status != SPObjectStatus.Upgrading)
		{
			return;
		}
		SafetyNetStruct[] array = null;
		try
		{
			ULS.SendTraceTag(1701143088u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Refreshing ThrottlingRules for SafetyNet.");
			array = provider.GetThrottlingRules();
			ULS.SendTraceTag(1701143089u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Fetched ThrottlingRules from provider.");
			if (!HasThrottlingRulesChanged(array))
			{
				return;
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1714840676u, ULSCat.msoulscat_SPS_BusinessData, ex, "LoadController::RefreshThrottlingRules failed: {0}", ex);
		}
		rwLock.AcquireReaderLock(300000);
		try
		{
			LockCookie lockCookie = rwLock.UpgradeToWriterLock(300000);
			try
			{
				if (array != null && array.Length > 0)
				{
					SafetyNetStruct[] array2 = array;
					foreach (SafetyNetStruct safetyNetStruct in array2)
					{
						ThrottleScopeRule throttleScopeRule = null;
						if (throttlingRules.ContainsKey(safetyNetStruct.ThrottleScope))
						{
							throttleScopeRule = throttlingRules[safetyNetStruct.ThrottleScope];
						}
						else
						{
							throttleScopeRule = new ThrottleScopeRule();
							throttlingRules[safetyNetStruct.ThrottleScope] = throttleScopeRule;
						}
						throttleScopeRule.AddRule(Id, safetyNetStruct.ThrottleType, new ThrottleConfigValues(safetyNetStruct.MaxLimit, safetyNetStruct.DefaultLimit, safetyNetStruct.Enabled, safetyNetStruct.ProxyId));
						ULS.SendTraceTag(1651651702u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Setting Rule, ThrottleScope : {0}, ThrottleType : {1}, MaxLimit : {2}, DefaultLimit : {3}", safetyNetStruct.ThrottleScope, safetyNetStruct.ThrottleType, safetyNetStruct.MaxLimit, safetyNetStruct.DefaultLimit);
					}
				}
				else
				{
					ULS.SendTraceTag(1701143090u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "No ThrottlingRules found.");
				}
				lastRefresh = array;
			}
			finally
			{
				rwLock.DowngradeFromWriterLock(ref lockCookie);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(1701143091u, ULSCat.msoulscat_SPS_BusinessData, ex2, "LoadController::RefreshThrottlingRules failed: {0}", ex2);
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
		ULS.SendTraceTag(1701143092u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Done refreshing ThrottlingRules for SafetyNet.");
	}

	private bool HasThrottlingRulesChanged(SafetyNetStruct[] safetyNetStructs)
	{
		if (lastRefresh == null && safetyNetStructs != null)
		{
			return true;
		}
		if (lastRefresh != null && safetyNetStructs == null)
		{
			return true;
		}
		if (lastRefresh.Length != safetyNetStructs.Length)
		{
			return true;
		}
		for (int i = 0; i < lastRefresh.Length; i++)
		{
			if (!lastRefresh[i].Equals(safetyNetStructs[i]))
			{
				return true;
			}
		}
		return false;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool disposing)
	{
		if (!disposed && disposing)
		{
			Stop();
		}
	}
}
