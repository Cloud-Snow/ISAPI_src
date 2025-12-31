using System;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities.Win32;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TopologyManager
{
	private const string InstallPathValueName = "InstallPath";

	private const string LocationPathValueName = "Location";

	private const string TemplatePathValueName = "TemplatePath";

	private const string StandaloneValueName = "ServerRole";

	private const string IsStandaloneSetupCompleteValueName = "IsStandaloneSetupComplete";

	private const string PortalAppPoolValueName = "PortalAppPool";

	private readonly ConfigurationDatabase m_ConfigurationDatabase;

	private object m_innerLock = new object();

	private TopologyLock m_TopologyLock;

	private TopologyValidatorCollection m_TopologyValidators;

	/// <summary>Obsolete.</summary>
	public bool IsSupportedTopology
	{
		get
		{
			if (!RequireSupportedTopology)
			{
				return true;
			}
			return TopologyClassification.Unsupported != GetClassification();
		}
	}

	internal static string InstallationPath
	{
		get
		{
			string text = null;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0");
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					return (string)safeRegistryKey.GetValue("InstallPath");
				}
			}
			catch
			{
				throw;
			}
		}
	}

	internal static string WebSrvEx12Path
	{
		get
		{
			string text = null;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0");
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					return (string)safeRegistryKey.GetValue("Location");
				}
			}
			catch
			{
				throw;
			}
		}
	}

	/// <summary>Obsolete.</summary>
	public static string TemplatePath
	{
		get
		{
			string text = null;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0");
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					return safeRegistryKey.GetValue("TemplatePath") as string;
				}
			}
			catch
			{
				throw;
			}
		}
	}

	/// <summary>Obsolete.</summary>
	public static bool IsStandalone
	{
		get
		{
			string text = null;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\WSS");
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					text = (string)safeRegistryKey.GetValue("ServerRole");
				}
			}
			catch
			{
				throw;
			}
			return text.Equals("SINGLESERVER", StringComparison.OrdinalIgnoreCase);
		}
	}

	internal static bool IsStandaloneSetupComplete
	{
		get
		{
			bool result = false;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0");
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					object value = safeRegistryKey.GetValue("IsStandaloneSetupComplete");
					if (value != null)
					{
						result = 0 != (int)value;
					}
				}
			}
			catch
			{
				throw;
			}
			return result;
		}
		set
		{
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0", writable: true);
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					safeRegistryKey.SetValue("IsStandaloneSetupComplete", value ? 1 : 0);
				}
			}
			catch
			{
				throw;
			}
		}
	}

	/// <summary>Obsolete.</summary>
	public static bool RequireSupportedTopology => false;

	/// <summary>Obsolete.</summary>
	public static string DefaultApplicationPoolName
	{
		get
		{
			string text = null;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0");
					if (safeRegistryKey == null)
					{
						throw new ProductKeyNullException();
					}
					return safeRegistryKey.GetValue("PortalAppPool") as string;
				}
			}
			catch
			{
				throw;
			}
		}
		set
		{
			try
			{
				using SafeRegistryKey safeRegistryKey = SafeRegistry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0", writable: true);
				if (safeRegistryKey == null)
				{
					throw new ProductKeyNullException();
				}
				if (value != null)
				{
					safeRegistryKey.SetValue("PortalAppPool", value);
				}
				else
				{
					safeRegistryKey.DeleteValue("PortalAppPool", throwOnMissingValue: false);
				}
			}
			catch (Exception ex)
			{
				PortalLog.LogStringTag(929593210u, ULSCat.msoulscat_SPS_AdministrationV2, "{0}", ex);
				throw;
			}
		}
	}

	internal static ApplicationPool DefaultApplicationPool
	{
		get
		{
			ApplicationPool result = null;
			string defaultApplicationPoolName = DefaultApplicationPoolName;
			if (defaultApplicationPoolName != null && defaultApplicationPoolName.Length != 0)
			{
				result = new ApplicationPool(defaultApplicationPoolName);
			}
			return result;
		}
		set
		{
			if (value != null)
			{
				DefaultApplicationPoolName = value.Name;
			}
			else
			{
				DefaultApplicationPoolName = null;
			}
		}
	}

	/// <summary>Obsolete.</summary>
	public static SqlConnectionString DefaultSqlConnectionString => ConfigurationDatabase.DefaultSqlConnectionString;

	internal SPFarm Farm => m_ConfigurationDatabase.Farm;

	internal static string WPPacksPath
	{
		get
		{
			string text = TemplatePath.TrimEnd(null);
			checked
			{
				if (text.EndsWith("TEMPLATE\\", StringComparison.OrdinalIgnoreCase))
				{
					text = text.Substring(0, text.Length - 9);
				}
				else if (text.EndsWith("TEMPLATE", StringComparison.OrdinalIgnoreCase))
				{
					text = text.Substring(0, text.Length - 8);
				}
				return Path.Combine(text, "WPPACKS\\");
			}
		}
	}

	/// <summary>Obsolete.</summary>
	public ConfigurationDatabase ConfigurationDatabase => m_ConfigurationDatabase;

	/// <summary>Obsolete.</summary>
	public static ConfigurationDatabase DefaultConfigurationDatabase => ConfigurationDatabase.Local;

	/// <summary>Obsolete.</summary>
	public Globals Globals => new Globals(this);

	/// <summary>Obsolete.</summary>
	public GlobalProperties GlobalProperties => new GlobalProperties(this);

	/// <summary>Obsolete.</summary>
	public TopologyLock Lock
	{
		get
		{
			if (m_TopologyLock == null)
			{
				lock (m_innerLock)
				{
					if (m_TopologyLock == null)
					{
						m_TopologyLock = new TopologyLock(this);
					}
				}
			}
			return m_TopologyLock;
		}
	}

	/// <summary>Obsolete.</summary>
	public bool IsJoined => SPFarm.Joined;

	/// <summary>Obsolete.</summary>
	public Guid ServerId
	{
		get
		{
			SPServer local = SPServer.Local;
			if (null == local)
			{
				return Guid.Empty;
			}
			return local.Id;
		}
	}

	internal static AdministrationCredentials AdministrationCredentials => new AdministrationCredentials();

	internal static ApplicationCredentials DefaultApplicationCredentials => new ApplicationCredentials();

	/// <summary>Obsolete.</summary>
	public VirtualServerCollection VirtualServers => new VirtualServerCollection(this);

	/// <summary>Obsolete.</summary>
	public PortalSiteCollection PortalSites => new PortalSiteCollection(this);

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	public TeamSiteCollection TeamSites => new TeamSiteCollection(this);

	/// <summary>Obsolete.</summary>
	public DatabaseCollection Databases => new DatabaseCollection(this);

	/// <summary>Obsolete.</summary>
	public DocumentWorkspaceCollection DocumentWorkspaces => new DocumentWorkspaceCollection(this);

	/// <summary>Obsolete.</summary>
	public ServerCollection Servers => new ServerCollection(this);

	/// <summary>Obsolete.</summary>
	public DatabaseServiceCollection DatabaseServices => new DatabaseServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public WebServiceCollection WebServices => new WebServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public TeamWebServiceCollection TeamWebServices => new TeamWebServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public SearchServiceCollection SearchServices => new SearchServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public IndexServiceCollection IndexServices => new IndexServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public SmtpServiceCollection SmtpServices => new SmtpServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public DocumentServiceCollection DocumentServices => new DocumentServiceCollection(this);

	/// <summary>Obsolete.</summary>
	public PortalUrlCollection PortalUrls => new PortalUrlCollection(this);

	internal TopologyValidatorCollection TopologyValidators
	{
		get
		{
			if (m_TopologyValidators == null)
			{
				m_TopologyValidators = new TopologyValidatorCollection();
			}
			return m_TopologyValidators;
		}
	}

	/// <summary>Note   The PortalUrl constructor throws an InvalidOperationException when you try to create a portal URL with a URL name that already exists. To avoid this issue, use a try/catch block around any PortalUrl constructors.</summary>
	public TopologyManager()
		: this(DefaultConfigurationDatabase)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	/// <param name="database"></param>
	public TopologyManager(string server, string database)
		: this(new ConfigurationDatabase(server, database))
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="configurationDatabase"></param>
	public TopologyManager(ConfigurationDatabase configurationDatabase)
	{
		if (configurationDatabase == null)
		{
			throw new InvalidConfigurationException();
		}
		m_ConfigurationDatabase = configurationDatabase;
	}

	/// <summary>Obsolete.</summary>
	public static TopologyManager Open()
	{
		ConfigurationDatabase defaultConfigurationDatabase = DefaultConfigurationDatabase;
		if (defaultConfigurationDatabase == null)
		{
			return null;
		}
		return new TopologyManager(defaultConfigurationDatabase);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	/// <param name="database"></param>
	public static TopologyManager Open(string server, string database)
	{
		return new TopologyManager(server, database);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="configurationDatabase"></param>
	public static TopologyManager Open(ConfigurationDatabase configurationDatabase)
	{
		if (configurationDatabase == null)
		{
			return null;
		}
		return new TopologyManager(configurationDatabase);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	/// <param name="database"></param>
	public static TopologyManager Create(string server, string database)
	{
		ConfigurationDatabase configurationDatabase = new ConfigurationDatabase(server, database);
		configurationDatabase.Install();
		return new TopologyManager(configurationDatabase);
	}

	/// <summary>Obsolete.</summary>
	[Obsolete("Use Microsoft.SharePoint.Administration.SPFarm::Join")]
	public TopologyManager Join()
	{
		PortalLog.ShouldLog(PortalLogLevel.Critical);
		PortalLog.LogStringTag(929593203u, ULSCat.msoulscat_SPS_AdministrationV2, "Enter TopologyManager.Join");
		try
		{
			PortalLog.LogStringTag(929593204u, ULSCat.msoulscat_SPS_AdministrationV2, "Open farm configuration database. ({0})", ConfigurationDatabase.SqlConnectionString.ToString("s"));
			SPFarm sPFarm = SPFarm.Open(ConfigurationDatabase.SqlConnectionString);
			PortalLog.LogStringTag(929593205u, ULSCat.msoulscat_SPS_AdministrationV2, "Join configuration database.");
			sPFarm.Join();
		}
		catch (Exception ex)
		{
			PortalLog.LogStringTag(929593206u, ULSCat.msoulscat_SPS_AdministrationV2, "{0}", ex);
			throw;
		}
		PortalLog.LogStringTag(929593207u, ULSCat.msoulscat_SPS_AdministrationV2, "Exit TopologyManager.Join");
		return new TopologyManager();
	}

	/// <summary>Obsolete.</summary>
	[Obsolete("Use Microsoft.SharePoint.Administration.SPFarm::Unjoin")]
	public void Unjoin()
	{
		PortalLog.ShouldLog(PortalLogLevel.Critical);
		PortalLog.LogStringTag(929593208u, ULSCat.msoulscat_SPS_AdministrationV2, "Enter TopologyManager.Unjoin");
		SPFarm farm = Farm;
		if (null != farm)
		{
			farm.Unjoin();
		}
		PortalLog.LogStringTag(929593209u, ULSCat.msoulscat_SPS_AdministrationV2, "Exit TopologyManager.Unjoin");
	}

	/// <summary>Obsolete.</summary>
	public TopologyClassification GetClassification()
	{
		TopologySnapshot snapshot = new TopologySnapshot(this);
		return GetClassification(snapshot);
	}

	private TopologyClassification GetClassification(TopologySnapshot snapshot)
	{
		TopologyClassification result = TopologyClassification.Unsupported;
		foreach (TopologyValidatorBase topologyValidator in TopologyValidators)
		{
			topologyValidator.Validate(snapshot);
			if (topologyValidator.IsValid)
			{
				result = topologyValidator.Classification;
				break;
			}
		}
		return result;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceClass"></param>
	public ServiceCollection Services(Guid serviceClass)
	{
		return new ServiceCollection(this, serviceClass);
	}

	internal static TopologyStatus ConvertToSPSTopologyStatus(SPObjectStatus spStatus)
	{
		if (SPObjectStatus.Disabled == spStatus || SPObjectStatus.Offline == spStatus)
		{
			return TopologyStatus.Offline;
		}
		return TopologyStatus.Online;
	}

	internal static SPObjectStatus ConvertToWSSTopologyStatus(TopologyStatus status)
	{
		if (TopologyStatus.Offline == status)
		{
			return SPObjectStatus.Disabled;
		}
		return SPObjectStatus.Online;
	}
}
