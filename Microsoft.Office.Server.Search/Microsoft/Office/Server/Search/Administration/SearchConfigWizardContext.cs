using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.TopologyExport;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("6ECC0087-89D2-4ef3-96EC-09D3447E519B")]
internal class SearchConfigWizardContext : SPPersistedObject
{
	[Persisted]
	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType actionType;

	[Persisted]
	private Guid newCreatedSearchAppGuid;

	[Persisted]
	private bool useSsl;

	[Persisted]
	private bool createSearchCenterSite = true;

	[Persisted]
	private int provisionerPort = -1;

	[Persisted]
	private string searchContactEmail;

	[Persisted]
	private Dictionary<int, DateTime> provisionStartingTimeDictionary;

	[Persisted]
	private Dictionary<int, TimeSpan> provisionTimeDictionary;

	[Persisted]
	private string defaultAccountUserName;

	[Persisted]
	private string applicationAccountUserName;

	[Persisted]
	private string osearchAccountUserName;

	[Persisted]
	private string topologySettingsXmlString;

	[Persisted]
	private SearchPerformanceLevel performanceLevel;

	[Persisted]
	private bool turnOnUserProfile = true;

	[Persisted]
	private string newSSAName;

	[Persisted]
	private bool newSSACloudIndex;

	[Persisted]
	private Microsoft.Office.Server.Search.Administration.TopologyScaleSize topologyScalesize = Microsoft.Office.Server.Search.Administration.TopologyScaleSize.TopologyScaleSize0To10Million;

	[Persisted]
	private bool hasUpdatedServiceAccounts;

	[Persisted]
	private string provisioningSSAFailureMessage;

	[Persisted]
	private Guid searchAdminWebServiceApplicationPoolId;

	[Persisted]
	private Guid searchManagerWebServiceApplicationPoolId;

	[Persisted]
	private Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus timerJobExitStatus;

	[Persisted]
	private string timerJobFailureMessage;

	[Persisted]
	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardSSAType ssaType;

	[Persisted]
	private string collection;

	[Persisted]
	private string fastSearchQueryServiceLocation;

	[Persisted]
	private string fastSearchAdminServiceLocation;

	[Persisted]
	private string fastSearchResourceStoreLocation;

	[Persisted]
	private string fastSearchAdminServiceAuthenticationUser;

	private TopologySettings topologySettings;

	private SearchServiceApplication searchApplication;

	private static SPPersistedObject MyParent => SearchService.Local;

	internal Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus TimerJobExitStatus
	{
		get
		{
			return timerJobExitStatus;
		}
		set
		{
			timerJobExitStatus = value;
		}
	}

	internal string TimerJobFailureMessage
	{
		get
		{
			return timerJobFailureMessage;
		}
		set
		{
			timerJobFailureMessage = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType ActionType
	{
		get
		{
			return actionType;
		}
		set
		{
			actionType = value;
		}
	}

	internal SPIisWebServiceApplicationPool SearchAdminWebServiceApplicationPool
	{
		get
		{
			if (searchAdminWebServiceApplicationPoolId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(searchAdminWebServiceApplicationPoolId) as SPIisWebServiceApplicationPool;
		}
		set
		{
			if (value == null)
			{
				searchAdminWebServiceApplicationPoolId = Guid.Empty;
			}
			else
			{
				searchAdminWebServiceApplicationPoolId = value.Id;
			}
		}
	}

	internal SPIisWebServiceApplicationPool SearchManagerWebServiceApplicationPool
	{
		get
		{
			if (searchManagerWebServiceApplicationPoolId == Guid.Empty)
			{
				return null;
			}
			return base.Farm.GetObject(searchManagerWebServiceApplicationPoolId) as SPIisWebServiceApplicationPool;
		}
		set
		{
			if (value == null)
			{
				searchManagerWebServiceApplicationPoolId = Guid.Empty;
			}
			else
			{
				searchManagerWebServiceApplicationPoolId = value.Id;
			}
		}
	}

	internal bool UpdatedServiceAccounts
	{
		get
		{
			return hasUpdatedServiceAccounts;
		}
		set
		{
			hasUpdatedServiceAccounts = value;
		}
	}

	internal string ProvisioningSSAFailureMessage
	{
		get
		{
			return provisioningSSAFailureMessage;
		}
		set
		{
			provisioningSSAFailureMessage = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.TopologyScaleSize TopologyScale
	{
		get
		{
			return topologyScalesize;
		}
		set
		{
			topologyScalesize = value;
		}
	}

	internal string NewSSAName
	{
		get
		{
			return newSSAName;
		}
		set
		{
			newSSAName = value;
		}
	}

	internal bool NewSSACloudIndex
	{
		get
		{
			return newSSACloudIndex;
		}
		set
		{
			newSSACloudIndex = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigWizardSSAType SSAType
	{
		get
		{
			return ssaType;
		}
		set
		{
			ssaType = value;
		}
	}

	internal string CollectionName
	{
		get
		{
			return collection;
		}
		set
		{
			collection = value;
		}
	}

	internal string SearchQueryServiceLocations
	{
		get
		{
			return fastSearchQueryServiceLocation;
		}
		set
		{
			fastSearchQueryServiceLocation = value;
		}
	}

	internal string SearchAdminServiceLocation
	{
		get
		{
			return fastSearchAdminServiceLocation;
		}
		set
		{
			fastSearchAdminServiceLocation = value;
		}
	}

	internal string SearchResourceStoreLocation
	{
		get
		{
			return fastSearchResourceStoreLocation;
		}
		set
		{
			fastSearchResourceStoreLocation = value;
		}
	}

	internal string SearchAdminServiceAuthentication
	{
		get
		{
			return fastSearchAdminServiceAuthenticationUser;
		}
		set
		{
			fastSearchAdminServiceAuthenticationUser = value;
		}
	}

	internal SearchPerformanceLevel PerformanceLevel
	{
		get
		{
			return performanceLevel;
		}
		set
		{
			performanceLevel = value;
		}
	}

	internal bool TurnOnUserProfile
	{
		get
		{
			return turnOnUserProfile;
		}
		set
		{
			turnOnUserProfile = value;
		}
	}

	internal bool IsCreatingNewSSA => SearchAppGuid == Guid.Empty;

	internal SearchServiceApplication SearchApplication
	{
		get
		{
			if (searchApplication == null)
			{
				Interlocked.CompareExchange(ref searchApplication, SearchApplication, null);
			}
			return searchApplication;
		}
		set
		{
			searchApplication = value;
		}
	}

	internal Guid SearchAppGuid => new Guid(base.Name);

	internal Guid NewCreatedSearchAppGuid
	{
		get
		{
			return newCreatedSearchAppGuid;
		}
		set
		{
			newCreatedSearchAppGuid = value;
		}
	}

	internal TopologySettings TopologySettings
	{
		get
		{
			if (topologySettings == null)
			{
				Interlocked.CompareExchange(ref topologySettings, LoadTopologySettingsFromPersistedXml(), null);
			}
			return topologySettings;
		}
		set
		{
			topologySettings = value;
		}
	}

	internal int ProvisionerPort
	{
		get
		{
			return provisionerPort;
		}
		set
		{
			provisionerPort = value;
			Update(ensure: true);
		}
	}

	internal bool UseSsl
	{
		get
		{
			return useSsl;
		}
		set
		{
			useSsl = value;
		}
	}

	internal bool CreateSearchCenterSite
	{
		get
		{
			return createSearchCenterSite;
		}
		set
		{
			createSearchCenterSite = value;
		}
	}

	internal string SearchContactEmail
	{
		get
		{
			return searchContactEmail;
		}
		set
		{
			searchContactEmail = value;
		}
	}

	internal string DefaultAccountUsername
	{
		get
		{
			return defaultAccountUserName;
		}
		set
		{
			defaultAccountUserName = value;
		}
	}

	internal string OSearchAccountUsername
	{
		get
		{
			return osearchAccountUserName;
		}
		set
		{
			osearchAccountUserName = value;
		}
	}

	internal string ApplicationAccountUsername
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(applicationAccountUserName))
			{
				return DefaultAccountUsername;
			}
			return applicationAccountUserName;
		}
		set
		{
			applicationAccountUserName = value;
		}
	}

	private Dictionary<int, DateTime> ProvisionStartingTimeDictionary
	{
		get
		{
			if (provisionStartingTimeDictionary == null)
			{
				Interlocked.CompareExchange(ref provisionStartingTimeDictionary, new Dictionary<int, DateTime>(), null);
			}
			return provisionStartingTimeDictionary;
		}
		set
		{
			provisionStartingTimeDictionary = value;
		}
	}

	private Dictionary<int, TimeSpan> ProvisionTimeDictionary
	{
		get
		{
			if (provisionTimeDictionary == null)
			{
				Interlocked.CompareExchange(ref provisionTimeDictionary, new Dictionary<int, TimeSpan>(), null);
			}
			return provisionTimeDictionary;
		}
		set
		{
			provisionTimeDictionary = value;
		}
	}

	public SearchConfigWizardContext()
	{
	}

	private SearchConfigWizardContext(Guid searchAppGuid, SPPersistedObject parent)
		: base(searchAppGuid.ToString(), parent)
	{
	}

	internal static void Create(Guid searchAppGuid)
	{
		SPWeb sPWeb = null;
		if (HttpContext.Current != null)
		{
			sPWeb = SPControl.GetContextWeb(HttpContext.Current);
		}
		if (sPWeb == null)
		{
			CreateContext(searchAppGuid);
			return;
		}
		bool allowUnsafeUpdates = sPWeb.AllowUnsafeUpdates;
		try
		{
			if (!sPWeb.AllowUnsafeUpdates)
			{
				sPWeb.AllowUnsafeUpdates = true;
			}
			CreateContext(searchAppGuid);
		}
		finally
		{
			if (allowUnsafeUpdates != sPWeb.AllowUnsafeUpdates)
			{
				sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	private static void CreateContext(Guid searchAppGuid)
	{
		Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext searchConfigWizardContext = new Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext(searchAppGuid, MyParent);
		searchConfigWizardContext.Update(ensure: true);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext GetInstance(Guid searchAppGuid)
	{
		return MyParent.GetChild<Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext>(searchAppGuid.ToString());
	}

	internal static void DeleteInstance(Guid searchAppId)
	{
		Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext instance = GetInstance(searchAppId);
		if (instance != null)
		{
			instance.Delete();
		}
	}

	public override void Update()
	{
		UpdateTopologySettingsXml();
		base.Update();
	}

	internal void SetProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id, TimeSpan provisionTime)
	{
		CheckSearchConfigWizardFinishStageId(id);
		ProvisionTimeDictionary[(int)id] = provisionTime;
	}

	internal void SetProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id, DateTime provisionStartingTime)
	{
		CheckSearchConfigWizardFinishStageId(id);
		ProvisionStartingTimeDictionary[(int)id] = provisionStartingTime;
	}

	internal bool ContainsProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id)
	{
		CheckSearchConfigWizardFinishStageId(id);
		return ProvisionStartingTimeDictionary.ContainsKey((int)id);
	}

	internal bool ContainsProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id)
	{
		CheckSearchConfigWizardFinishStageId(id);
		return ProvisionTimeDictionary.ContainsKey((int)id);
	}

	internal DateTime GetProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id)
	{
		CheckSearchConfigWizardFinishStageId(id);
		return ProvisionStartingTimeDictionary[(int)id];
	}

	internal TimeSpan GetProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id)
	{
		CheckSearchConfigWizardFinishStageId(id);
		return ProvisionTimeDictionary[(int)id];
	}

	internal static void CheckSearchConfigWizardFinishStageId(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId id)
	{
		if (!Enum.IsDefined(typeof(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId), id))
		{
			ArgumentOutOfRangeException ex = new ArgumentOutOfRangeException("id", id, "CheckSearchConfigWizardFinishStageId failed.");
			ULS.SendExceptionTag(1684746863u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw ex;
		}
	}

	private TopologySettings LoadTopologySettingsFromPersistedXml()
	{
		TopologySettings topologySettings = null;
		try
		{
			if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(topologySettingsXmlString))
			{
				topologySettings = new TopologySettings(topologySettingsXmlString);
			}
			if (topologySettings == null || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(topologySettings.AdminTopology.AdminComponentServer))
			{
				if (SearchAppGuid == Guid.Empty)
				{
					topologySettings = new TopologySettings();
				}
				else
				{
					try
					{
						topologySettings = new TopologySettings(SearchService.Service.SearchApplications.GetValue<SearchServiceApplication>(SearchAppGuid));
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1684746864u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ignore the new TopologySettings(ssa) threw exception:{0}.", ex.ToString());
						topologySettings = new TopologySettings();
					}
				}
			}
		}
		catch (FormatException ex2)
		{
			ULS.SendTraceTag(1684746865u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardContext.LoadTopologySettingsFromPersistedXml failed with exception: {0}.", ex2.ToString());
			throw;
		}
		catch (ArgumentNullException ex3)
		{
			ULS.SendTraceTag(1684746866u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardContext.LoadTopologySettingsFromPersistedXml failed with exception: {0}.", ex3.ToString());
			throw;
		}
		catch (XmlException ex4)
		{
			ULS.SendTraceTag(1684746867u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardContext.LoadTopologySettingsFromPersistedXml failed with exception: {0}.", ex4.ToString());
			throw;
		}
		return topologySettings;
	}

	private void UpdateTopologySettingsXml()
	{
		try
		{
			topologySettingsXmlString = TopologySettings.ToXml(TopologySettingsXmlOptions.WriteForTopolgyUI);
		}
		catch (FormatException ex)
		{
			ULS.SendTraceTag(1684746868u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardContext.UpdateTopologySettingsXml failed with exception: {0}.", ex.ToString());
			throw;
		}
		catch (ArgumentNullException ex2)
		{
			ULS.SendTraceTag(1684746869u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardContext.UpdateTopologySettingsXml failed with exception: {0}.", ex2.ToString());
			throw;
		}
		catch (XmlException ex3)
		{
			ULS.SendTraceTag(1684746870u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardContext.UpdateTopologySettingsXml failed with exception: {0}.", ex3.ToString());
			throw;
		}
	}

	internal void ClearTopologySettingsXml()
	{
		topologySettings = null;
	}

	internal void ClearTopologySettings()
	{
		topologySettingsXmlString = null;
		base.Update();
		topologySettings = null;
	}
}
