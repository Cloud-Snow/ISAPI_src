using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Net.Sockets;
using System.Security;
using System.Security.Permissions;
using System.ServiceProcess;
using System.Text;
using System.Web.Configuration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint.Administration;

/// <summary>Use the new <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> and <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> classes instead, to manage a Windows SharePoint Services deployment. (In Windows SharePoint Services 2.0, SPGlobalAdmin represented the top-level object for administration of a deployment, and is maintained for backward compatibility.)</summary>
[Obsolete("Most of the functionality in this class is available in SPFarm or SPWebService.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPGlobalAdmin : IDisposable
{
	/// <summary>Obsolete. In Windows SharePoint Services 2.0 the AdminPortMaxValue field indicated the name of the administration port, and is maintained for backward compatibility. </summary>
	public const string RequestFromAdminPort = "Microsoft.SharePoint.AdminPort";

	internal const string WEB_CONFIG_PATH = "config";

	internal const string LAYOUTS_PATH = "Template\\layouts";

	internal const string WPRESOURCES_PATH = "wpresources";

	internal const string ADMIN_PATH = "Template\\admin";

	internal const uint LCID_WILDCARD = 9999u;

	/// <summary>Obsolete. In Windows SharePoint Services 2.0 the AdminPortMaxValue field indicated the minimum value that could be used for the administrative port, and is maintained for backward compatibility. </summary>
	public const int AdminPortMinValue = 1150;

	/// <summary>Obsolete. In Windows SharePoint Services 2.0 the AdminPortMaxValue field indicated the maximum value that could be used for the administrative port, and is maintained for backward compatibility.</summary>
	public const int AdminPortMaxValue = 49151;

	private SPRequest m_Request;

	private SPGlobalConfig m_Config;

	private Version m_StsVersion;

	private Hashtable m_ApplicationPools;

	private SPVirtualServerCollection m_VirtualServers;

	/// <summary>Obsolete. In Windows SharePoint Services 2.0, the Config property got a global configuration object that contained configuration settings in the Windows SharePoint Services deployment, and is maintained for backward compatibility.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPGlobalConfig" /> object that contains global configuration settings.</returns>
	public SPGlobalConfig Config
	{
		get
		{
			if (m_Config == null)
			{
				m_Config = new SPGlobalConfig(this);
			}
			return m_Config;
		}
	}

	/// <summary>Obsolete. In Windows SharePoint Services 2.0, the Version property got the version of Windows SharePoint Services that is installed in the deployment, and is maintained for backward compatibility.</summary>
	/// <returns>A System.Version object that specifies the version of Windows SharePoint Services.</returns>
	public Version Version
	{
		get
		{
			if (m_StsVersion == null)
			{
				Request.GetSTSVersion(out var pbstrVersion);
				m_StsVersion = new Version(pbstrVersion);
			}
			return m_StsVersion;
		}
	}

	internal SPRequest Request
	{
		get
		{
			if (m_Request == null)
			{
				m_Request = SPFarm.Request;
			}
			return m_Request;
		}
	}

	/// <summary>Obsolete. In Windows SharePoint Services 2.0 the ServerCulture property got information about the culture represented on the virtual server, and is maintained for backward compatibility.</summary>
	/// <returns>A System.Globalization.CultureInfo object that provides information about the culture (such as the language, country/region, calendar, and cultural conventions associated with a specific culture) that is required for performing culture-specific operations such as casing, formatting dates and numbers, and comparing strings.</returns>
	public static CultureInfo ServerCulture => SPGlobal.ServerCulture;

	/// <summary>Obsolete. Gets or sets a Boolean value that specifies whether to allow updates to the database as a result of a GET request or without requiring a security validation. </summary>
	/// <returns>true to allow unsafe updates; otherwise, false.</returns>
	public bool AllowUnsafeUpdates
	{
		get
		{
			return Request.GetIgnoreCanary();
		}
		set
		{
			SetAllowUnsafeUpdates(value);
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPWebService.ApplicationPools" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> class to get the collection of Internet Information Services (IIS) application pools that are available to the service instead. (In Windows SharePoint Services 2.0, the ApplicationPools property got the IIS application pools for the virtual server, and is maintained for backward compatibility.)</summary>
	/// <returns>A System.Collections.IDictionary object that represents the application pools.</returns>
	[Obsolete("Use SPWebService.ApplicationPools instead.", false)]
	public IDictionary ApplicationPools
	{
		get
		{
			if (m_ApplicationPools == null)
			{
				m_ApplicationPools = new Hashtable();
				using SPIisService sPIisService = new SPIisService();
				foreach (SPIisApplicationPool applicationPool in sPIisService.ApplicationPools)
				{
					string value = applicationPool.CurrentIdentityType switch
					{
						IdentityType.LocalService => SPResource.GetString("LocalService"), 
						IdentityType.LocalSystem => SPResource.GetString("LocalSystem"), 
						IdentityType.NetworkService => SPResource.GetString("NetworkService"), 
						_ => applicationPool.Username, 
					};
					m_ApplicationPools.Add(applicationPool.Path, value);
				}
			}
			return m_ApplicationPools;
		}
	}

	/// <summary>Use the <see cref="Overload:Microsoft.SharePoint.Administration.SPWebApplication.GetResponseUri" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class to return the abolute root of the URI instead. (In Windows SharePoint Services 2.0 the AdminPortUrl property got the administration port used on the administration virtual server, and is maintained for backward compatibility.)</summary>
	/// <returns>An absolute uniform resource identifier (URI) that identifies the administration port.</returns>
	[Obsolete("Call SPAdministrationWebApplication.Local.GetResponseUri() instead.", false)]
	public Uri AdminPortUrl
	{
		get
		{
			if (SPFarm.Joined)
			{
				return SPAdministrationWebApplication.Local.GetResponseUri(SPUrlZone.Default);
			}
			throw new ArgumentException(SPResource.GetString("OperationInvalidInRemoteFarm"));
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPPersistedObject.Name" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPApplicationPool" /> class to identify the application pool instance instead. (In Windows SharePoint Services 2.0 the AdminPortApplicationPoolId property got the administrative application pool ID, and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the application pool ID.</returns>
	[Obsolete("Call SPAdministrationWebApplication.Local.ApplicationPool.Name instead.", false)]
	public string AdminPortApplicationPoolId => SPAdministrationWebApplication.Local.ApplicationPool.Name;

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPWebApplication.IisSettings" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationWebApplication" /> class to access the instance ID of the administration port instead. (In Windows SharePoint Services 2.0 the AdminPortIISInstanceId property got the administrative ID of the instance of Internet Information Services (IIS), and is maintained for backward compatibility.)</summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	[Obsolete("Use SPAdministrationWebApplication.Local.IisSettings instead.", false)]
	public int AdminPortIISInstanceId => SPAdministrationWebApplication.Local.GetLocalIisWebSites()[0].InstanceId;

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPWebService.WebApplications" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> class to get the collection of Web applications in the Web service instead. (In Windows SharePoint Services 2.0, the VirtualServerNames property got the collection of virtual server objects in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServerCollection" /> object that represents the virtual servers.</returns>
	[Obsolete("SPGlobalAdmin.VirtualServers is obsolete.  Use SPWebService.ContentService.WebApplications instead.", false)]
	public SPVirtualServerCollection VirtualServers
	{
		get
		{
			if (m_VirtualServers == null)
			{
				m_VirtualServers = new SPVirtualServerCollection();
			}
			return m_VirtualServers;
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPWebService.WebApplications" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> class to get the collection of Web applications in the Web service instead. (In Windows SharePoint Services 2.0, the VirtualServerNames property got the names of the virtual servers in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>A string array that contains the names of the virtual servers.</returns>
	[Obsolete("SPGlobalAdmin.VirtualServers is obsolete.  Use SPWebService.ContentService.WebApplications instead.", false)]
	public string[] VirtualServerNames
	{
		get
		{
			List<string> list = new List<string>();
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				SPWebService value = local.Services.GetValue<SPWebService>();
				if (value != null)
				{
					foreach (SPWebApplication webApplication in value.WebApplications)
					{
						list.Add(webApplication.Name);
					}
				}
			}
			return list.ToArray();
		}
	}

	/// <summary>The configuration database should not be accessed directly. (In Windows SharePoint Services 2.0, the ConfigDatabase property got the configuration database in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPConfigDatabase" /> object that represents the configuration database.</returns>
	[Obsolete("The configuration database should not be accessed directly.", false)]
	public SPConfigDatabase ConfigDatabase
	{
		get
		{
			SPConfigurationDatabase local = SPConfigurationDatabase.Local;
			if (local == null)
			{
				return null;
			}
			SafeSqlConnectionStringBuilder connectionString = local.ConnectionString;
			return new SPConfigDatabase(connectionString.DataSource, connectionString.InitialCatalog, connectionString.IntegratedSecurity, connectionString.UserID, connectionString.Password, Version);
		}
	}

	/// <summary>The configuration database should not be accessed directly. (In Windows SharePoint Services 2.0, the ConfigDatabaseServer property got the name of the configuration database server, and is maintained for backward compatibility.) </summary>
	/// <returns>A string that contains the name of the configuration database server.</returns>
	[Obsolete("The configuration database should not be accessed directly.", false)]
	public string ConfigDatabaseServer => ConfigDatabase?.Server;

	/// <summary>The configuration database should not be accessed directly. (In Windows SharePoint Services 2.0, the ConfigDatabaseName property got the name of the configuration database, and is maintained for backward compatibility.) </summary>
	/// <returns>A string that contains the name of the configuration database.</returns>
	[Obsolete("The configuration database should not be accessed directly.", false)]
	public string ConfigDatabaseName => ConfigDatabase?.Name;

	/// <summary>The authentication mode can vary for each database, and a database uses NT authentication if the <see cref="P:Microsoft.SharePoint.Administration.SPDatabase.Username" /> property is null. (In Windows SharePoint Services 2.0, the UseNtAuthenticationForDatabase property got a Boolean value that indicated whether Microsoft Windows NT authentication is used for the database, and is maintained for backward compatibility.) </summary>
	/// <returns>true if Windows NT authentication is used; otherwise, false.</returns>
	[Obsolete("The authentication mode can now vary for each database.  A database will use NT authentication if its Username property is null.", false)]
	public bool UseNtAuthenticationForDatabase
	{
		get
		{
			SPConfigurationDatabase local = SPConfigurationDatabase.Local;
			if (local == null)
			{
				return true;
			}
			return local.Username == null;
		}
	}

	/// <summary>The configuration database should not be accessed directly. (In Windows SharePoint Services 2.0, the ConfigDatabaseUser property got the user name of the administrator account for the configuration database, and is maintained for backward compatibility.) </summary>
	/// <returns>A string that contains the user name of the administrator account.</returns>
	[Obsolete("The configuration database should not be accessed directly.", false)]
	public string ConfigDatabaseUser => ConfigDatabase?.UserName;

	internal SqlSession ConfigurationDatabaseSqlSession => SPConfigurationDatabase.Local.SqlSession;

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPWebService.UsageSettings" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> class to get the collection of usage settings for the Web service instead. (In Windows SharePoint Services 2.0, the UsageSettings property got a usage settings object that encapsulated the settings for logging and usage processing, and is maintained for backward compatibility.) </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPUsageSettings" /> object that represents the settings.</returns>
	[Obsolete("Use SPWebService.AdministrationService.UsageSettings instead.", false)]
	public SPUsageSettings UsageSettings => SPWebService.AdministrationService.UsageSettings;

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.UpdateMailSettings(System.String,System.String,System.String,System.Int32)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationWebApplication" /> class to update default mail settings instead. (In Windows SharePoint Services 2.0 the OutboundSmtpServer property got the name of the SMTP server used for e-mail messages in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the name of the SMTP server.</returns>
	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	public string OutboundSmtpServer
	{
		get
		{
			SPOutboundMailServiceInstance outboundMailServiceInstance = SPAdministrationWebApplication.Local.OutboundMailServiceInstance;
			if (outboundMailServiceInstance != null)
			{
				return outboundMailServiceInstance.Server.Address;
			}
			return null;
		}
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.UpdateMailSettings(System.String,System.String,System.String,System.Int32)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationWebApplication" /> class to update default mail settings instead. (In Windows SharePoint Services 2.0, the MailFromAddress property got the From address used for e-mail in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the From address.</returns>
	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	public string MailFromAddress => SPAdministrationWebApplication.Local.OutboundMailSenderAddress;

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.UpdateMailSettings(System.String,System.String,System.String,System.Int32)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationWebApplication" /> class to update default mail settings instead. (In Windows SharePoint Services 2.0, the MailReplyToAddress property got the To address used for e-mail in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the To address.</returns>
	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	public string MailReplyToAddress => SPAdministrationWebApplication.Local.OutboundMailReplyToAddress;

	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	internal int OutboundMailPort => SPAdministrationWebApplication.Local.OutboundMailPort;

	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	internal bool? OutboundMailEnableSsl => SPAdministrationWebApplication.Local.OutboundMailEnableSsl;

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.UpdateMailSettings(System.String,System.String,System.String,System.Int32)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationWebApplication" /> class to update default mail settings instead. (In Windows SharePoint Services 2.0, the MailCodePage property got the language code page used for e-mail messages, and is maintained for backward compatibility.)</summary>
	/// <returns>A 32-bit integer that specifies the code page.</returns>
	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	public int MailCodePage => SPAdministrationWebApplication.Local.OutboundMailCodePage;

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.WebControls.FormDigest" /> class instead to implement security validation. (In Windows SharePoint Services 2.0, the AdminFormDigest property got the security validation that was used for a request in a SharePoint Central Administration page, and is maintained for backward compatibility.) </summary>
	/// <returns>A string that contains the security validation.</returns>
	[Obsolete("Include a FormDigest control instead.")]
	public string AdminFormDigest
	{
		get
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			SPStringCallback sPStringCallback = new SPStringCallback();
			if (null == local || local.Sites.Count < 1)
			{
				throw new ArgumentException();
			}
			Request.RenderFormDigest(local.Sites[0].Url, sPStringCallback);
			return sPStringCallback.StringResult;
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.Administration.SPWebService.CreateActiveDirectoryAccounts" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> class to specify whether Active Directory Domain Services accounts are created instead. (In Windows SharePoint Services 2.0, the AccountCreationModeEnabled property indicated whether account creation mode for Active Directory Domain Services is enabled, and is maintained for backward compatibility.) </summary>
	/// <returns>true if Active Directory account creation mode is enabled; otherwise, false.</returns>
	[Obsolete("Use SPWebService.ContentService.CreateActiveDirectoryAccounts instead.", false)]
	public bool AccountCreationModeEnabled => SPWebService.ContentService.CreateActiveDirectoryAccounts;

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPRegionalSettings.GlobalInstalledLanguages" /> property of the <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> class to get the languages installed in the Windows SharePoint Services deployment instead. (In Windows SharePoint Services 2.0, the InstalledLanguages property got the collection of installed languages, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLanguageCollection" /> object that represents the languages.</returns>
	[Obsolete("Use SPLanguageSettings.GetGlobalInstalledLanguages instead.", false)]
	public SPLanguageCollection InstalledLanguages => SPLanguageSettings.GetInstalledLanguages(Request, null, 15, 0u);

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPRegionalSettings.ServerLanguage" /> property of the <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> class to get the language used in the Web application instead. (In Windows SharePoint Services 2.0 the ServerLanguage property got the language used on the virtual server, and is maintained for backward compatibility.) </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLanguage" /> object that represents the language.</returns>
	[Obsolete("Use SPRegionalSettings.GlobalServerLanguage instead.", false)]
	public SPLanguage ServerLanguage => SPRegionalSettings.GetServerLanguage(Request, null, 0u);

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPRegionalSettings.TimeZones" /> property of the <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> class to get the collection of time zones used in a server farm instead. (In Windows SharePoint Services 2.0, the TimeZones property got the collection of time zones, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPTimeZoneCollection" /> object that represents the time zones.</returns>
	[Obsolete("Use SPRegionalSettings.TimeZones instead.", false)]
	public SPTimeZoneCollection TimeZones
	{
		get
		{
			object[,] regionalOptions = SPRegionalSettings.GetRegionalOptions(Request, null, SPRegionalSettingsType.TimeZones, 0u);
			return new SPTimeZoneCollection(regionalOptions);
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPSite.HostHeaderIsSiteName" /> property of the <see cref="T:Microsoft.SharePoint.SPSite" /> class to indicate whether the host header is used to uniquely identify the site collection instead. (In Windows SharePoint Services 2.0, the UseHostHeaderAsSiteName property got a Boolean value that indicated whether the host header was used as the name for the site collection on the virtual server, and is maintained for backward compatibility.) </summary>
	/// <returns>This value always equals false.</returns>
	[Obsolete("Use Microsoft.SharePoint.SPSite.HostHeaderIsSiteName instead.", false)]
	public bool UseHostHeaderAsSiteName => false;

	[SharePointPermission(SecurityAction.LinkDemand, UnsafeSaveOnGet = true)]
	private void SetAllowUnsafeUpdates(bool allowUnsafeUpdates)
	{
		Request.SetIgnoreCanary(allowUnsafeUpdates);
	}

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPGlobalAdmin" /> class.</summary>
	public SPGlobalAdmin()
	{
	}

	/// <summary>Obsolete. In Windows SharePoint Services 2.0, the CheckVirtualServerState method verified whether the virtual server was in the specified state, and is maintained for backward compatibility. </summary>
	/// <param name="nState">An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServerState" /> value that specifies a state for a virtual server.</param>
	public void CheckVirtualServerState(SPVirtualServerState nState)
	{
		switch (nState)
		{
		case SPVirtualServerState.NotAdministrable:
			throw new SPException(SPResource.GetString("VirtualServerNotAdministrable"));
		case SPVirtualServerState.NotNTFS:
			throw new SPException(SPResource.GetString("VirtualServerNotNTFS"));
		}
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.Lookup(System.Uri)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class to return a specified Web application instead. (In Windows SharePoint Services 2.0 the OpenVirtualServer method opened the virtual server, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the virtual server.</returns>
	/// <param name="uri">An absolute URI that specifies the virtual server.</param>
	[Obsolete("OpenVirtualServer is obsolete.  Use SPWebApplication.Lookup() instead.", false)]
	public SPVirtualServer OpenVirtualServer(Uri uri)
	{
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(uri);
		int instanceId = 0;
		bool flag = false;
		try
		{
			using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
			{
				SPIisWebSite.Lookup(uri, out instanceId);
				if (sPWebApplication != null)
				{
					List<SPIisWebSite> localIisWebSites = sPWebApplication.GetLocalIisWebSites();
					flag = localIisWebSites.Count != 0;
					foreach (SPIisWebSite item in localIisWebSites)
					{
						item.Dispose();
					}
				}
			}
		}
		catch
		{
			throw;
		}
		if (!flag)
		{
			if (instanceId != 0)
			{
				using (SPIisWebSite iisInstance = new SPIisWebSite(instanceId))
				{
					return new SPVirtualServer(iisInstance);
				}
			}
			return null;
		}
		SPUrlZone zone = sPWebApplication.AlternateUrls[SPAlternateUrl.Canonicalize(uri)]?.UrlZone ?? SPUrlZone.Default;
		using SPIisWebSite iisInstance2 = new SPIisWebSite(instanceId);
		return new SPVirtualServer(sPWebApplication, zone, iisInstance2);
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationBuilder" /> class to create a new Web application instead. (In Windows SharePoint Services 2.0 the ExtendVirtualServer method extended an Internet Information Services (IIS) Web site with Windows SharePoint Services,  and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="strDatabaseServer">A string that specifies the database server.</param>
	/// <param name="strDatabaseName">A string that contains the name of the database.</param>
	/// <param name="strUserName">A string that contains the user name for the administrator account. The parameter is required only if SQL authentication is used.</param>
	/// <param name="strPassword">A string that contains the password for the administrator account. The parameter is required only if SQL authentication is used.</param>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended Sample_URL is included as part of the URL.</param>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to indicate that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">A string that specifies a user name for the administrator account of the application pool. If is true, specify one of the following values: NetworkServiceLocalServiceLocalSystem</param>
	/// <param name="strAppPoolPassword">A string that specifies a password for the administrator account of the application pool. The parameter is required only if the parameter is set to true.</param>
	[Obsolete("SPGlobalAdmin.ExtendVirtualServer is obsolete.  To create a new Web application, use the SPWebApplicationBuilder class.", false)]
	public SPVirtualServer ExtendVirtualServer(string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword, Uri uri, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword)
	{
		return ExtendVirtualServer(strDatabaseServer, strDatabaseName, strUserName, strPassword, uri, bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, strAppPoolPassword, bAllowAnonymous: false, bEnsureNTLM: true);
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationBuilder" /> class to create a new Web application instead. (In Windows SharePoint Services 2.0 the ExtendVirtualServer method extended an Internet Information Services (IIS) Web site with Windows SharePoint Services,  and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="strDatabaseServer">A string that specifies the database server.</param>
	/// <param name="strDatabaseName">A string that contains the name of the database.</param>
	/// <param name="strUserName">A string that contains the user name for the administrator account. The parameter is required only if SQL authentication is used.</param>
	/// <param name="strPassword">A string that contains the password for the administrator account. The parameter is required only if SQL authentication is used.</param>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended Sample_URL is included as part of the URL.</param>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to indicate that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">A string that specifies a user name for the administrator account of the application pool. If is true, specify one of the following values: NetworkServiceLocalServiceLocalSystem</param>
	/// <param name="strAppPoolPassword">A string that specifies a password for the administrator account of the application pool. The parameter is required only if the parameter is set to true.</param>
	/// <param name="bAllowAnonymous">true to allow anonymous access; otherwise, false.</param>
	/// <param name="bEnsureNTLM">true to use NTLM for authentication; otherwise, false. The default value is false.</param>
	[Obsolete("SPGlobalAdmin.ExtendVirtualServer is obsolete.  To create a new Web application, use the SPWebApplicationBuilder class.", false)]
	public SPVirtualServer ExtendVirtualServer(string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword, Uri uri, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword, bool bAllowAnonymous, bool bEnsureNTLM)
	{
		return ExtendVirtualServerCore(bCreateContentDatabase: true, strDatabaseServer, strDatabaseName, strUserName, strPassword, uri, null, bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, SPSecureString.FromString(strAppPoolPassword), bAllowAnonymous, Guid.NewGuid(), bEnsureNTLM, bindHostHeaderInIis: false);
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationBuilder" /> class to create a new Web application instead. (In Windows SharePoint Services 2.0 the ExtendVirtualServer method extended an Internet Information Services (IIS) Web site with Windows SharePoint Services, and is maintained for backward compatibility.) </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended <paramref name="Sample_URL" /> is included as part of the URL.</param>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to indicate that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">A string that specifies a user name for the administrator account of the application pool. The <paramref name="strAppPoolUserName" /> parameter is required only if the <paramref name="bConfigurableAppPoolAccount" /> parameter is set to true. </param>
	/// <param name="strAppPoolPassword">A string that specifies a password for the administrator account of the application pool. The <paramref name="strAppPoolPassword" /> parameter is required only if the parameter is set to true.</param>
	[Obsolete("SPGlobalAdmin.ExtendVirtualServer is obsolete.  To create a new Web application, use the SPWebApplicationBuilder class.", false)]
	public SPVirtualServer ExtendVirtualServer(Uri uri, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword)
	{
		return ExtendVirtualServer(uri, bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, strAppPoolPassword, bAllowAnonymous: false, bEnsureNTLM: true);
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationBuilder" /> class to create a new Web application instead. (In Windows SharePoint Services 2.0 the ExtendVirtualServer method extended an Internet Information Services (IIS) Web site with Windows SharePoint Services,  and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended <paramref name="Sample_URL" /> is included as part of the URL.</param>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to indicate that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">A string that specifies a user name for the administrator account of the application pool. If true, specify one of the following values:NetworkServiceLocalServiceLocalSystem</param>
	/// <param name="strAppPoolPassword">A string that specifies a password for the administrator account of the application pool. The parameter is required only if the parameter is set to true.</param>
	/// <param name="bAllowAnonymous">true to allow anonymous access; otherwise, false.</param>
	/// <param name="bEnsureNTLM">true to use NTLM for authentication; otherwise, false. The default value is false.</param>
	[Obsolete("SPGlobalAdmin.ExtendVirtualServer is obsolete.  To create a new Web application, use the SPWebApplicationBuilder class.", false)]
	public SPVirtualServer ExtendVirtualServer(Uri uri, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword, bool bAllowAnonymous, bool bEnsureNTLM)
	{
		return ExtendVirtualServerCore(bCreateContentDatabase: false, null, null, null, null, uri, null, bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, SPSecureString.FromString(strAppPoolPassword), bAllowAnonymous, Guid.NewGuid(), bEnsureNTLM, bindHostHeaderInIis: false);
	}

	internal SPVirtualServer ExtendVirtualServerCore(bool bCreateContentDatabase, string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword, Uri uri, string strIisWebSiteName, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, SecureString sstrAppPoolPassword, bool bAllowAnonymous, Guid webAppId, bool bEnsureNTLM, bool bindHostHeaderInIis)
	{
		return ExtendVirtualServerCore(bCreateContentDatabase, bUseClaimsAuthentication: false, strDatabaseServer, strDatabaseName, strUserName, strPassword, uri, strIisWebSiteName, bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, sstrAppPoolPassword, bAllowAnonymous, webAppId, bEnsureNTLM, bindHostHeaderInIis);
	}

	internal SPVirtualServer ExtendVirtualServerCore(bool bCreateContentDatabase, bool bUseClaimsAuthentication, string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword, Uri uri, string strIisWebSiteName, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, SecureString sstrAppPoolPassword, bool bAllowAnonymous, Guid webAppId, bool bEnsureNTLM, bool bindHostHeaderInIis)
	{
		DirectoryInfo iisRootDirectory = null;
		string text = (bindHostHeaderInIis ? uri.Host : string.Empty);
		StringBuilder stringBuilder = new StringBuilder();
		if (strIisWebSiteName != null)
		{
			stringBuilder.Append(strIisWebSiteName);
			try
			{
				if (SPIisWebSite.LookupByServerComment(strIisWebSiteName, out var instanceId))
				{
					using SPIisWebSite sPIisWebSite = new SPIisWebSite(instanceId);
					using SPIisVirtualDirectory sPIisVirtualDirectory = sPIisWebSite.RootVirtualDirectory;
					iisRootDirectory = sPIisVirtualDirectory.Path;
				}
			}
			catch
			{
			}
		}
		else
		{
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, SPConstants.SharePointDefaultWebAppName, new object[2]
			{
				string.IsNullOrEmpty(text) ? string.Empty : text,
				uri.Port
			}));
		}
		SPWebApplication sPWebApplication = SPWebApplication.CreateDefaultInstance(SPWebService.ContentService, webAppId, strAppPoolId, bConfigurableAppPoolAccount ? IdentityType.SpecificUser : IdentityType.NetworkService, strAppPoolUserName, sstrAppPoolPassword, stringBuilder.ToString(), uri.Scheme == Uri.UriSchemeHttps, text, uri.Port, bAllowAnonymous, iisRootDirectory, uri, bEnsureNTLM, bCreateContentDatabase, strDatabaseServer, strDatabaseName, strUserName, strPassword, null, autoActivateFeatures: true);
		if (bUseClaimsAuthentication)
		{
			sPWebApplication.UseClaimsAuthentication = true;
			sPWebApplication.Update();
		}
		sPWebApplication.Provision();
		if (SPFarm.Local.TimerService.Instances.Count > 1)
		{
			SPWebApplicationProvisioningJobDefinition sPWebApplicationProvisioningJobDefinition = new SPWebApplicationProvisioningJobDefinition(sPWebApplication);
			sPWebApplicationProvisioningJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
			sPWebApplicationProvisioningJobDefinition.Update();
		}
		return new SPVirtualServer(sPWebApplication, SPUrlZone.Default);
	}

	/// <summary>To extend a Web application to a new Internet Information Services (IIS) Web site, add a new entry to the IIS settings through the <see cref="P:Microsoft.SharePoint.Administration.SPWebApplication.IisSettings" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class. Windows SharePoint Services automatically handles duplication of IIS Web sites on other computers in the server farm. (In Windows SharePoint Services 2.0, the ExtendVirtualServerInWebFarm method extended a virtual server in a server farm with Windows SharePoint Services,  and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended Sample_URL is included as part of the URL.</param>
	/// <param name="strVirtualServerName">A string that specifies the name of a virtual server that contains a content database to use for the extended server.</param>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to specify that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">A string that specifies a user name for the administrator account of the application pool. If true, specify one of the following values:NetworkServiceLocalServiceLocalSystem</param>
	/// <param name="strAppPoolPassword">A string that specifies a password for the administrator account of the application pool. The parameter is required only if the parameter is set to true.</param>
	[Obsolete("To extend a web application to a new iis web site, add a new entry to SPWebApplication.IisSettings.  Duplicating IIS Web Sites on other machines in the farm is now handled automattically.", false)]
	public SPVirtualServer ExtendVirtualServerInWebFarm(Uri uri, string strVirtualServerName, bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword)
	{
		return ExtendVirtualServerInWebFarm(uri, strVirtualServerName, bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, strAppPoolPassword, bAllowAnonymous: false, bEnsureNTLM: false);
	}

	/// <summary>To extend a Web application to a new Internet Information Services (IIS) Web site, add a new entry to the IIS settings through the <see cref="P:Microsoft.SharePoint.Administration.SPWebApplication.IisSettings" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class. Windows SharePoint Services automatically handles duplication of IIS Web sites on other computers in the server farm. (In Windows SharePoint Services 2.0, the ExtendVirtualServerInWebFarm method extended a virtual server in a server farm with Windows SharePoint Services, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended Sample_URL is included as part of the URL.</param>
	/// <param name="virtualServerName">A string that specifies the name of a virtual server that contains a content database to use for the extended server.</param>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="appPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to specify that the application pool account is configurable; otherwise, false.</param>
	/// <param name="appPoolUserName">A string that specifies a user name for the administrator account of the application pool. If true, specify one of the following values:NetworkServiceLocalServiceLocalSystem</param>
	/// <param name="appPoolPassword">A string that specifies a password for the administrator account of the application pool. The parameter is required only if the parameter is set to true.</param>
	/// <param name="bAllowAnonymous">true to allow anonymous access; otherwise, false.</param>
	/// <param name="bEnsureNTLM">true to use NTLM for authentication; otherwise, false. The default value is false.</param>
	[Obsolete("To extend a web application to a new iis web site, add a new entry to SPWebApplication.IisSettings.  Duplicating IIS Web Sites on other machines in the farm is now handled automattically.", false)]
	public SPVirtualServer ExtendVirtualServerInWebFarm(Uri uri, string virtualServerName, bool bCreateNewAppPool, string appPoolId, bool bConfigurableAppPoolAccount, string appPoolUserName, string appPoolPassword, bool bAllowAnonymous, bool bEnsureNTLM)
	{
		SPWebApplication value = SPWebService.ContentService.WebApplications.GetValue<SPWebApplication>(virtualServerName);
		if (value == null)
		{
			throw new ArgumentException(SPResource.GetString("ApplicationNotFound", virtualServerName));
		}
		SPUrlZone zone = SPUrlZone.Default;
		bool flag = true;
		bool flag2 = SPUtilityInternal.StsCompareStrings(uri.Scheme, Uri.UriSchemeHttps);
		foreach (KeyValuePair<SPUrlZone, SPIisSettings> iisSetting in value.IisSettings)
		{
			SPUrlZone key = iisSetting.Key;
			SPIisSettings value2 = iisSetting.Value;
			if (!flag2)
			{
				foreach (SPServerBinding serverBinding in value2.ServerBindings)
				{
					if (serverBinding.Port == uri.Port)
					{
						zone = key;
						flag = false;
						break;
					}
				}
			}
			else
			{
				foreach (SPSecureBinding secureBinding in value2.SecureBindings)
				{
					if (secureBinding.Port == uri.Port)
					{
						zone = key;
						flag = false;
						break;
					}
				}
			}
			if (!flag)
			{
				break;
			}
		}
		if (flag)
		{
			bool flag3 = false;
			foreach (SPUrlZone value3 in Enum.GetValues(typeof(SPUrlZone)))
			{
				if (!value.IisSettings.ContainsKey(value3))
				{
					flag3 = true;
					zone = value3;
					break;
				}
			}
			if (!flag3)
			{
				throw new InvalidOperationException(SPResource.GetString("CannotFindUnusedUrlZone"));
			}
		}
		return ExtendVirtualServerInWebFarm(uri, virtualServerName, zone, bAllowAnonymous, bEnsureNTLM);
	}

	/// <summary>To extend a Web application to a new Internet Information Services (IIS) Web site, add a new entry to the IIS settings through the <see cref="P:Microsoft.SharePoint.Administration.SPWebApplication.IisSettings" /> property of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class. Windows SharePoint Services automatically handles duplication of IIS Web sites on other computers in the server farm. (In Windows SharePoint Services 2.0, the ExtendVirtualServerInWebFarm method extended a virtual server in a server farm with Windows SharePoint Services,  and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the extended virtual server.</returns>
	/// <param name="uri">An absolute URI for the virtual server, which includes the host name, port number, and custom URL information. For example, if the URI is http://Server_Name:Port_Number/Sample_URL, when the virtual server is extended Sample_URL is included as part of the URL.</param>
	/// <param name="virtualServerName">A string that specifies the name of a virtual server that contains a content database to use for the extended server.</param>
	/// <param name="zone">An <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that specifies the URL zone.</param>
	/// <param name="bAllowAnonymous">true to allow anonymous access; otherwise, false.</param>
	/// <param name="bEnsureNTLM">true to use NTLM for authentication; otherwise, false. The default value is false.</param>
	[Obsolete("To extend a web application to a new iis web site, add a new entry to SPWebApplication.IisSettings.  Duplicating IIS Web Sites on other machines in the farm is now handled automattically.", false)]
	public SPVirtualServer ExtendVirtualServerInWebFarm(Uri uri, string virtualServerName, SPUrlZone zone, bool bAllowAnonymous, bool bEnsureNTLM)
	{
		SPWebApplication value = SPWebService.ContentService.WebApplications.GetValue<SPWebApplication>(virtualServerName);
		if (value == null)
		{
			throw new ArgumentException(SPResource.GetString("ApplicationNotFound", virtualServerName));
		}
		if (!value.IisSettings.ContainsKey(zone))
		{
			SPIisSettings value2;
			if (SPIisWebSite.Lookup(uri, out var instanceId))
			{
				using SPIisWebSite sPIisWebSite = new SPIisWebSite(instanceId);
				string serverComment = sPIisWebSite.ServerComment;
				value2 = value.CreateIisSettingsObject(serverComment, SPUtilityInternal.StsCompareStrings(uri.Scheme, Uri.UriSchemeHttps), string.Empty, uri.Port, bAllowAnonymous, bEnsureNTLM, sPIisWebSite.RootVirtualDirectory.Path, value.Farm);
			}
			else
			{
				string serverComment = string.Format(CultureInfo.InvariantCulture, SPConstants.SharePointDefaultWebAppName, new object[2]
				{
					string.Empty,
					uri.Port
				});
				value2 = value.CreateIisSettingsObject(serverComment, SPUtilityInternal.StsCompareStrings(uri.Scheme, Uri.UriSchemeHttps), string.Empty, uri.Port, bAllowAnonymous, bEnsureNTLM, null, value.Farm);
			}
			value.IisSettings.Add(zone, value2);
			value.AlternateUrls.SetResponseUrl(new SPAlternateUrl(uri, zone));
			value.AlternateUrls.Update();
			value.Update();
		}
		else
		{
			string serverComment = value.IisSettings[zone].ServerComment;
		}
		value.Provision();
		if (SPFarm.Local.TimerService.Instances.Count > 1)
		{
			SPWebApplicationProvisioningJobDefinition sPWebApplicationProvisioningJobDefinition = new SPWebApplicationProvisioningJobDefinition(value);
			sPWebApplicationProvisioningJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
			sPWebApplicationProvisioningJobDefinition.Update();
		}
		return new SPVirtualServer(value, zone);
	}

	/// <summary>To remove Windows SharePoint Services from an Internet Information Services (IIS) Web site, remove the IISSettings object from the Web application that the site is serving, and call the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.Unprovision" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class. (In Windows SharePoint Services 2.0 the UnextendVirtualServer method removed Windows SharePoint Services from the virtual server, and is maintained for backward compatibility.)</summary>
	/// <param name="uri">An absolute URI that specifies the server.</param>
	/// <param name="bDropContentDB">true to also delete the content database; otherwise, false.</param>
	[Obsolete("To remove SharePoint from an IIS Web Site, remove the IISSettings object from the Web application that the site is serving, and call SPWebApplication.Unprovision().", false)]
	public void UnextendVirtualServer(Uri uri, bool bDropContentDB)
	{
		UnextendVirtualServer(uri, bDropContentDB, bDropIisSites: false);
	}

	internal void UnextendVirtualServer(Uri uri, bool bDropContentDB, bool bDropIisSites)
	{
		if (!SPIisWebSite.Lookup(uri, out var instanceId))
		{
			throw new ArgumentException(SPResource.GetString("IIsWebSiteNotFound", uri.ToString()));
		}
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(uri);
		if (sPWebApplication == null)
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", uri.ToString()));
		}
		SPUrlZone urlZone = sPWebApplication.AlternateUrls[SPAlternateUrl.Canonicalize(uri)].UrlZone;
		SPVirtualServer sPVirtualServer;
		using (SPIisWebSite iisInstance = new SPIisWebSite(instanceId))
		{
			sPVirtualServer = new SPVirtualServer(iisInstance);
		}
		sPVirtualServer.InitializeApplicationComponents(sPWebApplication, urlZone);
		UnextendVirtualServer(sPVirtualServer, bDropContentDB, bDropIisSites);
	}

	/// <summary>To remove Windows SharePoint Services from an Internet Information Services (IIS) Web site, remove the IISSettings object from the Web application that the site is serving, and call the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.Unprovision" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class. (In Windows SharePoint Services 2.0 the UnextendVirtualServer method removed Windows SharePoint Services from the virtual server, and is maintained for backward compatibility.)</summary>
	/// <param name="vs">An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the server from which to remove Windows SharePoint Services.</param>
	/// <param name="bDropContentDB">true to also delete the content database; otherwise, false.</param>
	[Obsolete("To remove SharePoint from an IIS Web Site, remove the IISSettings object from the Web application that the site is serving, and call SPWebApplication.Unprovision().", false)]
	public void UnextendVirtualServer(SPVirtualServer vs, bool bDropContentDB)
	{
		UnextendVirtualServer(vs, bDropContentDB, bDropIisSites: false);
	}

	internal void UnextendVirtualServer(SPVirtualServer vs, bool bDropContentDB, bool bDropIisSites)
	{
		if (vs.State != SPVirtualServerState.Ready)
		{
			return;
		}
		SPWebApplication webApplication = vs.WebApplication;
		if (webApplication.IisSettings.Count > 0 && webApplication.IisSettings.TryGetValue(vs.Zone, out var value))
		{
			string[] serverComments = new string[1] { value.ServerComment };
			string[] vdirs = new string[1] { value.Path.ToString() };
			bool flag = webApplication.IisSettings.Count == 1;
			SPWebApplication.UnprovisionIisWebSites(bDropIisSites, serverComments, webApplication.ApplicationPool.Name);
			SPSolution.RetractSolutions(webApplication.Farm, webApplication.Id, vdirs, serverComments, flag);
			if (SPFarm.Local.TimerService.Instances.Count > 1)
			{
				SPIisWebsiteUnprovisioningJobDefinition sPIisWebsiteUnprovisioningJobDefinition = new SPIisWebsiteUnprovisioningJobDefinition(bDropIisSites, serverComments, webApplication.ApplicationPool.Name, vdirs, webApplication.Id, flag);
				sPIisWebsiteUnprovisioningJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
				sPIisWebsiteUnprovisioningJobDefinition.Update();
			}
			webApplication.IisSettings.Remove(vs.Zone);
			if (vs.Zone != SPUrlZone.Default)
			{
				webApplication.AlternateUrls.UnsetResponseUrl(vs.Zone);
				webApplication.AlternateUrls.Update();
			}
			webApplication.Update();
		}
		if (!bDropContentDB)
		{
			return;
		}
		foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
		{
			contentDatabase.Unprovision();
		}
		webApplication.Delete();
	}

	/// <summary>The Administration Web application is created when the server farm is created. To provision the Central Administration Web site on a server, enable the Central Administration Web service instead. (In Windows SharePoint Services 2.0 the CreateAdminVirtualServer method created an administration virtual server, and is maintained for backward compatibility.)</summary>
	/// <returns>An absolute URI that represents the new administration virtual server.</returns>
	/// <param name="bCreateNewAppPool">Windows SharePoint Services 3.0 uses information in the configuration database to create an administrative Web application and ignores this parameter. In Windows SharePoint Services 2.0, true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">Windows SharePoint Services 3.0 uses information in the configuration database to create an administrative Web application and ignores this parameter. In Windows SharePoint Services 2.0, a string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">Windows SharePoint Services 3.0 uses information in the configuration database to create an administrative Web application and ignores this parameter. In Windows SharePoint Services 2.0, true to specify that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">Windows SharePoint Services 3.0 uses information in the configuration database to create an administrative Web application and ignores this parameter. In Windows SharePoint Services 2.0, a string that specifies a user name for the administrator account of the application pool. This parameter is required only if the <paramref name="bConfigurableAppPoolAccount" /> parameter contains true.</param>
	/// <param name="strAppPoolPassword">Windows SharePoint Services 3.0 uses information in the configuration database to create an administrative Web application and ignores this parameter. In Windows SharePoint Services 2.0, a string that specifies a password for the administrator account of the application pool. This parameter is required only if the <paramref name="bConfigurableAppPoolAccount" /> parameter contains true.</param>
	[Obsolete("The Administration Web application is now created at the same time as the server farm.  To provision the central administration site on a server, enable the central administration web service instance.", false)]
	public Uri CreateAdminVirtualServer(bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword)
	{
		Log(7, "Creating admin virtual server.");
		if (!SPFarm.Joined)
		{
			throw new InvalidOperationException(SPResource.GetString("AdminVSCreatedInNullFarm"));
		}
		SPServer local = SPServer.Local;
		foreach (SPServiceInstance serviceInstance in local.ServiceInstances)
		{
			if (serviceInstance.Service.Id == SPWebService.AdministrationService.Id)
			{
				serviceInstance.Provision();
				break;
			}
		}
		return SPAdministrationWebApplication.Local.GetResponseUri(SPUrlZone.Default);
	}

	internal static int GenerateRandomPort()
	{
		return GenerateRandomPort(0);
	}

	internal static int GenerateRandomPort(int initialValue)
	{
		using ServiceController serviceController = new ServiceController("W3SVC");
		ServiceControllerStatus status = serviceController.Status;
		if (serviceController.Status != ServiceControllerStatus.Running)
		{
			try
			{
				serviceController.Start();
			}
			catch (Exception)
			{
			}
		}
		string machineName = Environment.MachineName;
		bool flag = false;
		int i = 0;
		Random random = new Random();
		int num = initialValue;
		if (initialValue == 0)
		{
			num = random.Next(1150, 49151);
		}
		for (; i < 48001; i++)
		{
			if (flag)
			{
				break;
			}
			try
			{
				using (new TcpClient(machineName, num))
				{
				}
			}
			catch (Exception)
			{
				flag = true;
			}
			if (!flag)
			{
				num = random.Next(1150, 49151);
			}
		}
		if (!flag)
		{
			throw new SPException(SPResource.GetString("CantFindUnusedPort"));
		}
		if (status == ServiceControllerStatus.Stopped)
		{
			try
			{
				serviceController.Stop();
			}
			catch (Exception)
			{
			}
		}
		return num;
	}

	/// <summary>To change the port number of the administration site, update the <see cref="T:Microsoft.SharePoint.Administration.SPIisSettings" /> object associated with the administration Web application that is returned by SPAdministrationWebApplication.Local, and call the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.Provision" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class. (In Windows SharePoint Services 2.0 the SetAdminPort method set the port number for the administration virtual server.)</summary>
	/// <param name="nPort">A 32-bit integer that specifies the port number.</param>
	/// <param name="bSsl">true to specify that Secure Sockets Layer (SSL) protocol is used; otherwise, false.</param>
	[Obsolete("To change the port of the administration site, update the SPIisSettings associated with SPAdministrationWebApplication.Local and call SPWebApplication.Provision().", false)]
	public void SetAdminPort(int nPort, bool bSsl)
	{
		SetAdminPort(nPort, bSsl, bCreateJob: true);
	}

	internal void SetAdminPort(int nPort, bool bSsl, bool bCreateJob)
	{
		if (!SPFarm.Joined)
		{
			throw new InvalidOperationException(SPResource.GetString("OperationInvalidInRemoteFarm"));
		}
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		SPIisSettings sPIisSettings = local.IisSettings[SPUrlZone.Default];
		if (bSsl)
		{
			SPSecureBinding sPSecureBinding;
			if (sPIisSettings.SecureBindings.Count == 0)
			{
				sPSecureBinding = new SPSecureBinding();
				sPIisSettings.SecureBindings.Add(sPSecureBinding);
			}
			else
			{
				sPSecureBinding = sPIisSettings.SecureBindings[0];
			}
			sPSecureBinding.Port = nPort;
			sPIisSettings.ServerBindings.Clear();
		}
		else
		{
			SPServerBinding sPServerBinding;
			if (sPIisSettings.ServerBindings.Count == 0)
			{
				sPServerBinding = new SPServerBinding();
				sPIisSettings.ServerBindings.Add(sPServerBinding);
			}
			else
			{
				sPServerBinding = sPIisSettings.ServerBindings[0];
			}
			sPServerBinding.Port = nPort;
			sPIisSettings.SecureBindings.Clear();
		}
		SPAlternateUrlCollection alternateUrls = local.AlternateUrls;
		UriBuilder uriBuilder = new UriBuilder(alternateUrls.GetResponseUrl(SPUrlZone.Default).Uri);
		uriBuilder.Port = nPort;
		uriBuilder.Host = Environment.MachineName;
		if (bSsl)
		{
			uriBuilder.Scheme = Uri.UriSchemeHttps;
		}
		else
		{
			uriBuilder.Scheme = Uri.UriSchemeHttp;
		}
		alternateUrls.SetResponseUrl(new SPAlternateUrl(uriBuilder.Uri, SPUrlZone.Default));
		alternateUrls.Update();
		local.Update();
		local.Provision();
		if (bCreateJob && SPFarm.Local.TimerService.Instances.Count > 1)
		{
			SPWebApplicationProvisioningJobDefinition sPWebApplicationProvisioningJobDefinition = new SPWebApplicationProvisioningJobDefinition(local);
			sPWebApplicationProvisioningJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
			sPWebApplicationProvisioningJobDefinition.Update();
		}
	}

	/// <summary>Use SPAdministrationWebApplication.Local to return the administration Web application through which to change the application pool. (In Windows SharePoint Services 2.0 the SetAdminPortAppPool method specified an application pool in Internet Information Services (IIS) for the administration server.)</summary>
	/// <param name="bCreateNewAppPool">true to create an application pool; otherwise, false.</param>
	/// <param name="strAppPoolId">A string that specifies an ID for the application pool.</param>
	/// <param name="bConfigurableAppPoolAccount">true to specify that the application pool account is configurable; otherwise, false.</param>
	/// <param name="strAppPoolUserName">A string that specifies a user name for the administrator account of the application pool. The parameter is required only if the <paramref name="bConfigurableAppPoolAccount" /> parameter contains true.</param>
	/// <param name="strAppPoolPassword">A string that specifies a password for the administrator account of the application pool. The parameter is required only if the <paramref name="bConfigurableAppPoolAccount" /> parameter contains true.</param>
	[Obsolete("Use SPAdministrationWebApplication.Local to change this setting.", false)]
	public void SetAdminPortAppPool(bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword)
	{
		SetAdminPortAppPool(bCreateNewAppPool, strAppPoolId, bConfigurableAppPoolAccount, strAppPoolUserName, strAppPoolPassword, IdentityType.SpecificUser, bDeployPool: true, bProvision: true);
	}

	internal void SetAdminPortAppPool(bool bCreateNewAppPool, string strAppPoolId, bool bConfigurableAppPoolAccount, string strAppPoolUserName, string strAppPoolPassword, IdentityType identity, bool bDeployPool, bool bProvision)
	{
		Log(7, "Changing admin virtual server's application pool");
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		SPWebService administrationService = SPWebService.AdministrationService;
		SPApplicationPool applicationPool = local.ApplicationPool;
		SPApplicationPool sPApplicationPool = new SPApplicationPool(strAppPoolId, administrationService);
		using (SPIisApplicationPool sPIisApplicationPool = new SPIisApplicationPool(strAppPoolId))
		{
			if (bCreateNewAppPool && sPIisApplicationPool.Exists)
			{
				throw new SPDuplicateObjectException(sPApplicationPool);
			}
			if (!bCreateNewAppPool && !sPIisApplicationPool.Exists)
			{
				throw new SPException(SPResource.GetString("AppPoolDoesNotExist", strAppPoolId));
			}
		}
		SPApplicationPool sPApplicationPool2 = administrationService.ApplicationPools.Ensure(sPApplicationPool);
		if (bConfigurableAppPoolAccount)
		{
			sPApplicationPool2.CurrentIdentityType = identity;
			sPApplicationPool2.Username = strAppPoolUserName;
			sPApplicationPool2.SecurePassword = SPSecureString.FromString(strAppPoolPassword);
		}
		sPApplicationPool2.Update();
		SPServer.AddMemberToLocalAdministrationWorkerProcessGroup(sPApplicationPool2.Username);
		SPServer.SetMemberInLocalFarmAdministrationGroup(sPApplicationPool2.Username);
		local.ApplicationPool = sPApplicationPool2;
		local.Update();
		if (bDeployPool)
		{
			local.ApplicationPool.Deploy();
		}
		if (bCreateNewAppPool && applicationPool.Id != sPApplicationPool2.Id)
		{
			applicationPool.Delete();
			applicationPool.Recycle();
		}
		if (bProvision)
		{
			local.Provision();
			if (SPFarm.Local.TimerService.Instances.Count > 1)
			{
				SPWebApplicationProvisioningJobDefinition sPWebApplicationProvisioningJobDefinition = new SPWebApplicationProvisioningJobDefinition(local);
				sPWebApplicationProvisioningJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
				sPWebApplicationProvisioningJobDefinition.Update();
			}
		}
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebServiceInstance.Unprovision" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstance" /> class to remove the Web service from the server. (In Windows SharePoint Services 2.0, the DeleteAdminVirtualServer method was used to delete the administration virtual server, and is maintained for backward compatibility.) </summary>
	[Obsolete("DeleteAdminVirtualServer is obsolete.  Call SPWebServiceInstance.LocalAdministration.Unprovision() instead.", false)]
	public void DeleteAdminVirtualServer()
	{
		SPWebServiceInstance localAdministration = SPWebServiceInstance.LocalAdministration;
		if (localAdministration != null)
		{
			localAdministration.Unprovision();
		}
	}

	/// <summary>Use the <see cref="Overload:Microsoft.SharePoint.Administration SPFarm.Create" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> class to create a configuration database instead. (In Windows SharePoint Services 2.0, the CreateConfigDatabase method was used to create a configuration database based on the specified database server, database name, account name, and password, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPGlobalConfig" /> object.</returns>
	/// <param name="strDatabaseServer">A string that specifies the database server.</param>
	/// <param name="strDatabaseName">A string that contains the name of the new database.</param>
	/// <param name="strUserName">A string that contains the user name for the administrator account. This parameter is required only if SQL authentication is used.</param>
	/// <param name="strPassword">A string that contains the password for the administrator account. This parameter is required only if SQL authentication is used.</param>
	[Obsolete("Use SPFarm.Create instead.")]
	public SPConfigDatabase CreateConfigDatabase(string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword)
	{
		throw new NotSupportedException();
	}

	/// <summary>Use the <see cref="Overload:Microsoft.SharePoint.Administration SPFarm.Create" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> class to create a configuration database instead. (In Windows SharePoint Services 2.0, the CreateConfigDatabase method was used to create a configuration database based on the specified database server, database name, user name, password, account information for Active Directory Domain Services (AD DS), and a Boolean value that specifies whether to use the host header as the name for a site, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPGlobalConfig" /> object.</returns>
	/// <param name="strDatabaseServer">A string that specifies the database server.</param>
	/// <param name="strDatabaseName">A string that contains the name of the new database.</param>
	/// <param name="strUserName">A string that contains the user name to use for the administrator account. This parameter is required only if SQL authentication is used.</param>
	/// <param name="strPassword">A string that specifies a password for the administrator account. This parameter is required only if SQL authentication is used.</param>
	/// <param name="bHostHeaderAsSiteName">true to use the host name as the site name; otherwise, false.</param>
	/// <param name="bIsADMode">true to automatically create accounts in AD DS when a site is created; otherwise, false.</param>
	/// <param name="strADDomain">A string that specifies an Active Directory domain.</param>
	/// <param name="strADOU">A string that specifies an Active Directory organizational unit.</param>
	[Obsolete("Use SPFarm.Create instead.")]
	public SPConfigDatabase CreateConfigDatabase(string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword, bool bHostHeaderAsSiteName, bool bIsADMode, string strADDomain, string strADOU)
	{
		throw new NotSupportedException();
	}

	/// <summary>In Windows SharePoint Services 2.0 the UpgradeApplication method upgraded the administrative virtual server, and is maintained for backward compatibility.</summary>
	[Obsolete("UpgradeApplication() is a deprecated method")]
	public void UpgradeApplication()
	{
		UpgradeConfigDB(bForceUpgrade: false);
	}

	/// <summary>In Windows SharePoint Services 2.0 the UpgradeConfigDB method upgraded the configuration database, and is maintained for backward compatibility.</summary>
	[Obsolete("UpgradeConfigDB() is a deprecated method")]
	public void UpgradeConfigDB()
	{
		UpgradeConfigDB(bForceUpgrade: false);
	}

	/// <summary>In Windows SharePoint Services 2.0 the UpgradeConfigDB method upgraded the configuration database, and is maintained for backward compatibility.</summary>
	/// <param name="bForceUpgrade">true to force upgrade of the database; otherwise, false.</param>
	[Obsolete("UpgradeConfigDB() is a deprecated method")]
	public void UpgradeConfigDB(bool bForceUpgrade)
	{
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPFarm.Join" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> class to add a local computer to the server farm instead. (In Windows SharePoint Services 2.0 the UpdateConfigDatabaseConnection method was used to update the connection to the configuration database, and is maintained for backward compatibility.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPConfigDatabase" /> object that represents the configuration database.</returns>
	/// <param name="strDatabaseServer">A string that specifies the database server.</param>
	/// <param name="strDatabaseName">A string that contains the name of the new database.</param>
	/// <param name="strUserName">A string that contains the user name for the administrator account. The parameter is required only if SQL authentication is used.</param>
	/// <param name="strPassword">A string that contains the password for the administrator account. The parameter is required only if SQL authentication is used.</param>
	[Obsolete("Use SPFarm.Join() instead.")]
	public SPConfigDatabase UpdateConfigDatabaseConnection(string strDatabaseServer, string strDatabaseName, string strUserName, string strPassword)
	{
		throw new NotSupportedException();
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPFarm.Unjoin" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> class to remove the local server from the server farm instead. (In Windows SharePoint Services 2.0, the DeleteConfigDB method was used to delete the configuration database and all associated information, and is maintained for backward compatibility.) </summary>
	[Obsolete("Use SPFarm.UnJoin()instead.", false)]
	public void DeleteConfigDB()
	{
		SPConfigurationDatabase local = SPConfigurationDatabase.Local;
		if (local != null)
		{
			local.Farm.Unjoin();
			local.Delete();
		}
	}

	/// <summary>In Windows SharePoint Services 2.0 the RegisterASPNETClient method installed script files for validating the client computer, and is maintained for backward compatibility.</summary>
	[Obsolete("This method is no longer necessary.", false)]
	public void RegisterASPNETClient()
	{
		SPProvisioningAssistant.RegisterAspNetClientFiles();
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWindowsServiceInstance.Provision" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWindowsServiceInstance" /> class to provision the database service instead. (In Windows SharePoint Services 2.0 the StartDBService method started the specified database server as a service in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	/// <param name="strDatabaseServer">A string that contains the name of the database server.</param>
	[Obsolete("Call SPWindowsServiceInstance.Provision().", false)]
	public void StartDBService(string strDatabaseServer)
	{
		string instanceFromServerName = SPSqlConnectionString.GetInstanceFromServerName(strDatabaseServer);
		if (instanceFromServerName != null && !(instanceFromServerName == string.Empty))
		{
			string text = $"MSSQL${instanceFromServerName}";
			SPWindowsServiceInstance.Enable(text, autoStart: true);
			SPAdvApi32.StartService(text);
		}
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWindowsServiceInstance.Provision" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPWindowsServiceInstance" /> class to provision the timer service instead. (In Windows SharePoint Services 2.0 the StartTimerService started the SharePoint Timer service for scheduled background processes in the Windows SharePoint Services deployment, and is maintained for backward compatibility.)</summary>
	[Obsolete("Call SPWindowsServiceInstance.Provision().", false)]
	public void StartTimerService()
	{
		SPTimerServiceInstance.Local.Start();
	}

	internal TraceSeverity SPLogSeverityToULSTraceSeverity(SPLogSeverity severity)
	{
		if (severity <= SPLogSeverity.Error)
		{
			return TraceSeverity.Unexpected;
		}
		if (severity <= SPLogSeverity.Warning)
		{
			return TraceSeverity.Monitorable;
		}
		if (severity <= SPLogSeverity.Infrequent)
		{
			return TraceSeverity.High;
		}
		if (severity <= SPLogSeverity.Common)
		{
			return TraceSeverity.Medium;
		}
		return TraceSeverity.Verbose;
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPDiagnosticsService.SetAll(Microsoft.SharePoint.Administration.TraceSeverity)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPDiagnosticsService" /> class instead. (In Windows SharePoint Services 2.0 the SetLogThreshold method got a logging threshold value that specified the highest level for which messages are logged in the Windows SharePoint Services error log, and is maintained for backward compatibility.)</summary>
	/// <param name="iThreshold">A 32-bit integer that specifies the level of severity.</param>
	[Obsolete("Use the SPDiagnosticsService.SetAll(TraceSeverity) api instead.", false)]
	public void SetLogThreshold(int iThreshold)
	{
		Request.LogHelper(SPREQUEST_LOGHELPER_ENUM.SPREQUEST_LOGHELPER_SETTHRESHOLD, iThreshold, null);
		if (!(SPDiagnosticsService.Local == null))
		{
			IDiagnosticsManager local = SPDiagnosticsService.Local;
			if (local != null)
			{
				local.SetAll(SPLogSeverityToULSTraceSeverity((SPLogSeverity)iThreshold));
				local.Update();
			}
		}
	}

	/// <summary>In Windows SharePoint Services 2.0, the Log method created an entry in the Windows SharePoint Services error log, and is maintained for backward compatibility. For information about how to log errors in Windows SharePoint Services 3.0, see Trace Logs.</summary>
	/// <param name="iSeverity">A 32-bit integer that specifies the level of severity to report in the log.</param>
	/// <param name="strMessage">A string that contains the description used in the log for the specified severity.</param>
	[Obsolete("This method is obsolete.", false)]
	public void Log(int iSeverity, string strMessage)
	{
		Request.LogHelper(SPREQUEST_LOGHELPER_ENUM.SPREQUEST_LOGHELPER_LOG, iSeverity, strMessage);
	}

	/// <summary>In Windows SharePoint Services 2.0, the ListCustomGlobalWebTemplates method returned a list of the global site templates available for instantiating sites across virtual servers on a front-end Web server, and is maintained for backward compatibility. </summary>
	/// <returns>A string that contains the name, LCID, ID, and description for each global site template.</returns>
	/// <param name="lcid">A 32-bit unsigned integer that specifies the locale identifier (LCID).</param>
	[Obsolete("Web Templates are now accessed via SPWebService.", false)]
	public string ListCustomGlobalWebTemplates(uint lcid)
	{
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			throw new SPException(SPResource.GetString("DoesNotSupportWebTemplate"));
		}
		StringBuilder stringBuilder = new StringBuilder(contentService.GalleryCustomTemplates.Count * 40);
		foreach (SPPersistedCustomWebTemplate galleryCustomTemplate in contentService.GalleryCustomTemplates)
		{
			if (lcid == 9999 || lcid == galleryCustomTemplate.LocaleId)
			{
				stringBuilder.Append(galleryCustomTemplate.ToString());
			}
		}
		return stringBuilder.ToString();
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPPersistedChildCollection`1.Add(`0)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedCustomWebTemplateCollection" /> class to add a template to the collection of custom site collection templates instead. (In Windows SharePoint Services 2.0, the AddCustomGlobalWebTemplate method added a site template to the site template gallery, and is maintained for backward compatibility.)</summary>
	/// <param name="strFwp">A string that contains the full path for the site template file.</param>
	/// <param name="strTitle">A string that contains the display name for the site template.</param>
	/// <param name="strDescription">A string that contains the description for the site template.</param>
	[Obsolete("Web Templates are now accessed via SPWebService.", false)]
	public void AddCustomGlobalWebTemplate(string strFwp, string strTitle, string strDescription)
	{
		int TemplateID = -1;
		uint lang = 0u;
		try
		{
			Request.GetInfoFromCabinet(strFwp, out lang, out TemplateID);
		}
		catch (SPException)
		{
			throw new SPException(SPResource.GetString("CannotParseWebTemplateFile", strFwp));
		}
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			throw new SPException(SPResource.GetString("DoesNotSupportWebTemplate"));
		}
		contentService.GalleryCustomTemplates.Add(new SPPersistedCustomWebTemplate(contentService, contentService.m_GalleryCustomTemplateRefCount++, TemplateID, strTitle, strDescription, strFwp, lang));
		contentService.Update();
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPPersistedChildCollection`1.Remove(System.Guid)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedCustomWebTemplateCollection" /> class to delete the template instead. (In Windows SharePoint Services 2.0, the DeleteCustomGlobalWebTemplate method was used to delete the specified global site template, and is maintained for backward compatibility.) </summary>
	/// <param name="strTitle">A string that contains the display name of the site template.</param>
	/// <param name="lcid">An unsigned 32-bit integer that specifies the locale ID of the template.</param>
	[Obsolete("Web Templates are now accessed via SPWebService.", false)]
	public void DeleteCustomGlobalWebTemplate(string strTitle, uint lcid)
	{
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			throw new SPException(SPResource.GetString("DoesNotSupportWebTemplate"));
		}
		ArrayList arrayList = new ArrayList();
		foreach (SPPersistedCustomWebTemplate galleryCustomTemplate in contentService.GalleryCustomTemplates)
		{
			if ((lcid == 9999 || lcid == galleryCustomTemplate.LocaleId) && SPUtility.StsCompareStrings(galleryCustomTemplate.Title, strTitle))
			{
				arrayList.Add(galleryCustomTemplate.Id);
			}
		}
		if (arrayList.Count == 0)
		{
			throw new SPException(SPResource.GetString("NoWebTemplatesDeleted", strTitle));
		}
		foreach (Guid item in arrayList)
		{
			contentService.GalleryCustomTemplates.Remove(item);
		}
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPSolution" /> class and other related solution objects to deploy Web Parts instead. (In Windows SharePoint Services 2.0, the EnumWPPacks method returned a string that contained the URL and file name of the specified installed Web Part package, or a string that contained a list of all the Web Part packages currently installed on the specified virtual server or front-end Web server, and is maintained for backward compatibility.) </summary>
	/// <returns>A string that contains information about one or more installed Web Part packages and whose format depends on which parameters are used.</returns>
	/// <param name="strName">A string that contains the name of a Web Part package or that contains null.</param>
	/// <param name="strUrl">A string that contains the URL for the virtual server or that contains null.</param>
	/// <param name="bEntireFarm">true to list Web Part packages currently installed on a server farm; otherwise, false or null.</param>
	[Obsolete("Use the SPSolution objects instead.", false)]
	public string EnumWPPacks(string strName, string strUrl, bool bEntireFarm)
	{
		SPSolutionCollection solutions = SPFarm.Local.Solutions;
		StringBuilder stringBuilder = new StringBuilder(1024);
		SPWebApplication webapp = null;
		SPUrlZone zone = SPUrlZone.Default;
		if (strUrl != null && strUrl.Length > 0)
		{
			webapp = WebApplicationFromUrl(strUrl);
			Uri uri = new Uri(strUrl);
			SPAlternateUrl sPAlternateUrl = SPAlternateUrl.Lookup(uri);
			if (sPAlternateUrl != null)
			{
				zone = sPAlternateUrl.UrlZone;
			}
		}
		if (strName != null && strName.Length > 0)
		{
			SPSolution sPSolution = solutions[strName];
			if (sPSolution == null)
			{
				throw new SPException(SPResource.GetString("SolutionNotInStore", strName));
			}
			if (!sPSolution.IsWebPartPackage)
			{
				throw new SPException(SPResource.GetString("SolutionUseDisplaySolution"));
			}
			foreach (SPSolutionLanguagePack languagePack in sPSolution.LanguagePacks)
			{
				stringBuilder.Append(EnumWPLangPack(sPSolution.Name, languagePack, webapp, zone, bEntireFarm));
			}
		}
		else
		{
			foreach (SPSolution item in solutions)
			{
				if (!item.IsWebPartPackage)
				{
					continue;
				}
				foreach (SPSolutionLanguagePack languagePack2 in item.LanguagePacks)
				{
					stringBuilder.Append(EnumWPLangPack(item.Name, languagePack2, webapp, zone, bEntireFarm));
				}
			}
		}
		return stringBuilder.ToString();
	}

	[Obsolete("Use the SPSolution objects instead.", false)]
	private string EnumWPLangPack(string wppackName, SPSolutionLanguagePack langpack, SPWebApplication webapp, SPUrlZone zone, bool bEntireFarm)
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		if (langpack.LocaleId != 0)
		{
			wppackName = wppackName + "/" + Convert.ToString(langpack.LocaleId, CultureInfo.InvariantCulture);
		}
		if (webapp != null)
		{
			string empty = string.Empty;
			SPSolutionLanguagePack.DeploymentConfig deploymentConfig = langpack.DeploymentConfigs[webapp.Id.ToString()];
			if (deploymentConfig == null)
			{
				return string.Empty;
			}
			empty = string.Concat(wppackName, ", ", webapp.GetResponseUri(zone), "\n");
			if (bEntireFarm)
			{
				foreach (Guid serverId in deploymentConfig.ServerIds)
				{
					SPServer sPServer = (SPServer)SPFarm.Local.GetObject(serverId);
					stringBuilder.Append(sPServer.Name + ", ");
					stringBuilder.Append(empty);
				}
			}
			else
			{
				stringBuilder.Append(empty);
			}
		}
		else
		{
			string empty2 = string.Empty;
			if (langpack.DeploymentConfigs.Count == 0)
			{
				string text = SPResource.GetString("WppackNotDeployed");
				return wppackName + ", " + text + "\n";
			}
			foreach (SPSolutionLanguagePack.DeploymentConfig deploymentConfig2 in langpack.DeploymentConfigs)
			{
				Guid id = new Guid(deploymentConfig2.Name);
				SPWebApplication sPWebApplication = langpack.Farm.GetObject(id) as SPWebApplication;
				if (!(sPWebApplication != null))
				{
					continue;
				}
				empty2 = string.Concat(wppackName, ", ", sPWebApplication.GetResponseUri(zone), "\n");
				if (bEntireFarm)
				{
					foreach (Guid serverId2 in deploymentConfig2.ServerIds)
					{
						stringBuilder.Append(serverId2.ToString() + ", ");
						stringBuilder.Append(empty2);
					}
				}
				else
				{
					stringBuilder.Append(empty2);
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal static SPWebApplication WebApplicationFromUrl(string url)
	{
		if (url.IndexOf('\\') >= 0)
		{
			throw new SPException(SPResource.GetString("InvalidUrl", url));
		}
		Uri uri;
		try
		{
			uri = new Uri(url);
		}
		catch (Exception innerEx)
		{
			throw new SPException(SPResource.GetString("InvalidUrl", url), innerEx);
		}
		if (uri.Fragment.Length > 0 || uri.Query.Length > 0)
		{
			throw new UriFormatException();
		}
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(uri);
		if (sPWebApplication == null)
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", url));
		}
		if (!SPSolution.IsWebApplicationReady(sPWebApplication))
		{
			throw new SPException(SPResource.GetString("SolutionNeedsWssWebApplication", sPWebApplication.GetResponseUri(SPUrlZone.Default).ToString()));
		}
		return sPWebApplication;
	}

	internal static Collection<SPWebApplication> ListWebApplicationsFromUrl(string url)
	{
		Collection<SPWebApplication> collection = new Collection<SPWebApplication>();
		if (url != null)
		{
			collection.Add(WebApplicationFromUrl(url));
		}
		else
		{
			SPWebService contentService = SPWebService.ContentService;
			foreach (SPWebApplication webApplication in contentService.WebApplications)
			{
				if (SPSolution.IsWebApplicationReady(webApplication))
				{
					collection.Add(webApplication);
				}
			}
		}
		return collection;
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPSolution" /> class and other related solution objects to deploy Web Parts instead. (In Windows SharePoint Services 2.0, the AddWPPack method either enabled a Web Part package that was already installed on the virtual server and added it to the Web Part gallery, or installed and enabled a Web Part package and added it to the Web Part gallery, and is maintained for backward compatibility.) </summary>
	/// <param name="strPathname">A string that contains the full file system path for the Web Part package to install. If not specified, <paramref name="strName" /> must be specified. The <paramref name="strPathname" /> parameter is used in conjunction with the <paramref name="strURL" /> parameter. If <paramref name="strURL" /> contains null, the Web Part package is installed on all virtual servers on the front-end Web server; otherwise, the package is installed on the virtual server specified by <paramref name="strURL" />.</param>
	/// <param name="strBaseName">A string that contains the file name of the installed Web Part package to enable. If not specified, <paramref name="strPathname" /> must be specified. The <paramref name="strName" /> parameter is used in conjunction with the <paramref name="strURL" /> parameter. If <paramref name="strURL" /> contains null, the Web Part package is enabled for all virtual servers on the front-end Web server; otherwise, the package is enabled for the virtual server specified by <paramref name="strURL" />.</param>
	/// <param name="nLang">An unsigned 32-bit integer that specifies the locale ID for the Web Part package. This parameter can be 0 or any valid LCID (such as 1033 for English).</param>
	/// <param name="strUrl">A string that contains the URL for the virtual server. The <paramref name="strURL" /> parameter is used in conjunction with the <paramref name="strName" /> or <paramref name="strPathname" /> parameter. If <paramref name="strURL" /> is set to null, the Web Part Package specified by the <paramref name="strName" /> parameter is enabled for all virtual servers on the front-end Web server, or the Web Part package specified by the <paramref name="strPathname" /> parameter is installed on all virtual servers on the front-end Web server. </param>
	/// <param name="bGlobalInstall">true to install the Web Part package to each front-end Web server in a server farm; otherwise, false.</param>
	/// <param name="bForce">true to overwrite an existing Web Part package with a new version; otherwise, false.</param>
	/// <param name="logWriter">A System.IO.TextWriter object that is used to write an error log to the text stream. This parameter can contain null.</param>
	[Obsolete("Use the SPSolution objects instead.", false)]
	public int AddWPPack(string strPathname, string strBaseName, uint nLang, string strUrl, bool bGlobalInstall, bool bForce, TextWriter logWriter)
	{
		SPSolutionCollection solutions = SPFarm.Local.Solutions;
		bool flag = false;
		SPSolutionLanguagePack sPSolutionLanguagePack = null;
		if (strPathname != null && strBaseName != null)
		{
			throw new SPException(SPResource.GetString("NoFileAndName"));
		}
		if (strPathname == null && strBaseName == null)
		{
			throw new SPException(SPResource.GetString("OneOfFileAndName"));
		}
		if (nLang != 0 && !bGlobalInstall)
		{
			throw new SPException(SPResource.GetString("WppackLangPacksNeedsGlobalInst"));
		}
		SPSolution sPSolution;
		if (strPathname != null)
		{
			strPathname = strPathname.ToLower();
			string fileName = Path.GetFileName(strPathname);
			sPSolution = solutions[fileName];
			if (sPSolution != null)
			{
				sPSolutionLanguagePack = sPSolution.GetLanguagePack(nLang);
				if (sPSolutionLanguagePack != null)
				{
					if (!sPSolutionLanguagePack.IsWebPartPackage)
					{
						throw new SPException(SPResource.GetString("SolutionUseAddSolution"));
					}
					if (!bForce)
					{
						throw new SPException(SPResource.GetString("PackageAlreadyInstalled"));
					}
					SPFarmSolutionPackage solnPackage = SPSolutionLanguagePack.CreateSolutionPackageFromFile(strPathname);
					sPSolutionLanguagePack.UpdateCabFile(solnPackage, strPathname);
				}
			}
			if (sPSolution == null || sPSolutionLanguagePack == null)
			{
				sPSolution = solutions.Add(strPathname, nLang);
			}
			flag = true;
		}
		else
		{
			sPSolution = solutions[strBaseName];
			if (sPSolution == null)
			{
				throw new SPException(SPResource.GetString("SolutionNotInStore", strBaseName));
			}
		}
		if (sPSolution.IsWebPartPackage)
		{
			try
			{
				Collection<SPWebApplication> webApplications = ListWebApplicationsFromUrl(strUrl);
				if (sPSolutionLanguagePack == null)
				{
					sPSolutionLanguagePack = sPSolution.EnsureLanguagePack(nLang);
				}
				if (bGlobalInstall)
				{
					SQM.DpIncrementOne(SQMDP.DATAID_SOLUTIONFARMDEPLOYWEBPARTPACKAGEGLOBAL);
				}
				else
				{
					SQM.DpIncrementOne(SQMDP.DATAID_SOLUTIONFARMDEPLOYWEBPARTPACKAGEBIN);
				}
				sPSolutionLanguagePack.DeployLocalCore(bGlobalInstall, webApplications, useAdminService: false, bForce, checkIfDeployed: true, null);
			}
			catch (Exception)
			{
				if (flag)
				{
					try
					{
						if (sPSolutionLanguagePack != null && !sPSolutionLanguagePack.Deployed)
						{
							solutions.Remove(sPSolution.Name, nLang);
						}
					}
					catch
					{
					}
				}
				throw;
			}
			if (sPSolutionLanguagePack != null)
			{
				if (sPSolutionLanguagePack.LastOperationResult == SPSolutionOperationResult.DeploymentSucceeded)
				{
					return 0;
				}
				if (sPSolutionLanguagePack.LastOperationResult == SPSolutionOperationResult.DeploymentWarningsOccurred)
				{
					logWriter?.WriteLine(sPSolutionLanguagePack.LastOperationDetails);
					return 1;
				}
				logWriter?.WriteLine(sPSolutionLanguagePack.LastOperationDetails);
				return 2;
			}
			return 2;
		}
		if (flag)
		{
			try
			{
				solutions.Remove(sPSolution.Name, nLang);
			}
			catch (Exception)
			{
			}
			throw new SPException(SPResource.GetString("SolutionUseAddSolution"));
		}
		throw new SPException(SPResource.GetString("SolutionUseDeploySolution"));
	}

	/// <summary>Use the <see cref="T:Microsoft.SharePoint.Administration.SPSolution" /> class and other related solution objects to deploy Web Parts instead. (In Windows SharePoint Services 2.0, the RemoveWPPack method disabled the specified Web Part package and removed it from the Web Part gallery of the server, and is maintained for backward compatibility.) </summary>
	/// <returns>A 32-bit integer.</returns>
	/// <param name="strBaseName">A string that contains the name of the Web Part package.</param>
	/// <param name="nLang">An unsigned 32-bit integer that specifies the locale ID for the Web Part package. This parameter can contain null.</param>
	/// <param name="strUrl">A string that specifies the URL of the Web Part package.</param>
	/// <param name="logWriter">A System.IO.TextWriter object that is used to write an error log to the text stream. This parameter can contain null.</param>
	[Obsolete("Use the SPSolution objects instead.", false)]
	public int RemoveWPPack(string strBaseName, uint nLang, string strUrl, TextWriter logWriter)
	{
		SPSolutionCollection solutions = SPFarm.Local.Solutions;
		SPSolution sPSolution = solutions[strBaseName];
		SPSolutionLanguagePack sPSolutionLanguagePack = null;
		SPDeployStatus sPDeployStatus = SPDeployStatus.Success;
		if (sPSolution == null)
		{
			throw new SPException(SPResource.GetString("SolutionNotInStore", strBaseName));
		}
		if (sPSolution.IsWebPartPackage)
		{
			Collection<SPWebApplication> webApplications = ListWebApplicationsFromUrl(strUrl);
			sPSolutionLanguagePack = sPSolution.EnsureLanguagePack(nLang);
			try
			{
				SQM.DpIncrementOne(SQMDP.DATAID_SOLUTIONFARMRETRACT);
				sPSolutionLanguagePack.RetractLocalCore(webApplications, useAdminService: false, SPCompatibilityRange.AllVersions);
			}
			catch (Exception ex)
			{
				if (sPSolutionLanguagePack.DeploymentConfigs.Count == 0)
				{
					solutions.Remove(strBaseName, nLang);
					throw new SPException(SPResource.GetString("SolutionRemovedButRetractionErrors", ex.Message));
				}
				throw;
			}
			if (sPSolutionLanguagePack.LastOperationResult == SPSolutionOperationResult.RetractionWarningsOccurred)
			{
				logWriter?.WriteLine(sPSolutionLanguagePack.LastOperationDetails);
				sPDeployStatus = SPDeployStatus.Warning;
			}
			else if (sPSolutionLanguagePack.LastOperationResult == SPSolutionOperationResult.RetractionSucceeded)
			{
				sPDeployStatus = SPDeployStatus.Success;
			}
			else
			{
				logWriter?.WriteLine(sPSolutionLanguagePack.LastOperationDetails);
				sPDeployStatus = SPDeployStatus.Error;
			}
			if (sPSolutionLanguagePack.DeploymentConfigs.Count == 0)
			{
				solutions.Remove(strBaseName, nLang);
			}
			return (int)sPDeployStatus;
		}
		throw new SPException(SPResource.GetString("SolutionUseRetractSolution"));
	}

	/// <summary>In Windows SharePoint Services 2.0, the IIS6EnableSTS method specified whether to enable Windows SharePoint Services in Internet Information Services (IIS) version 6, and is maintained for backward compatibility.</summary>
	/// <param name="bEnable">true to enable Windows SharePoint Services in IIS; otherwise, false.</param>
	[Obsolete("This method is no longer necessary.", false)]
	public void IIS6EnableSTS(bool bEnable)
	{
	}

	/// <summary>The configuration cache is now refreshed automatically by the timer service. (In Windows SharePoint Services 2.0 the RefreshConfigCache method refreshed the configuration cache, and is maintained for backward compatibility.)</summary>
	[Obsolete("SPGlobalAdmin.RefreshConfigCache() is obsolete.  The configuration cache is now refreshed automatically by the timer service.", false)]
	public void RefreshConfigCache()
	{
	}

	/// <summary>The configuration cache is now refreshed automatically by the timer service. (In Windows SharePoint Services 2.0 the RefreshConfigCache method refreshed the configuration cache based on the specified virtual server and on a Boolean value that indicated whether the SharePoint administrators group account had changed, and is maintained for backward compatibility.) </summary>
	/// <param name="guidVirtualServerId">A System.Guid that specifies the virtual server.</param>
	/// <param name="bAdminGroupChanged">true to indicate that the SharePoint administrators group account is changed; otherwise, false.</param>
	[Obsolete("SPGlobalAdmin.RefreshConfigCache() is obsolete.  The configuration cache is now refreshed automatically by the timer service.", false)]
	public void RefreshConfigCache(Guid guidVirtualServerId, bool bAdminGroupChanged)
	{
	}

	/// <summary>The configuration cache is now refreshed automatically by the timer service. (In Windows SharePoint Services 2.0 the RefreshConfigCacheOnRemoteServers method refreshed the configuration cache on remote servers in the server farm, and is maintained for backward compatibility.)</summary>
	[Obsolete("SPGlobalAdmin.RefreshConfigCache() is obsolete.  The configuration cache is now refreshed automatically by the timer service.", false)]
	public void RefreshConfigCacheOnRemoteServers()
	{
	}

	/// <summary>The configuration cache is now refreshed automatically by the timer service. (In Windows SharePoint Services 2.0 the RefreshConfigCacheOnRemoteServers method refreshed the configuration cache on remote servers in the server farm based on the specified virtual server and on a Boolean value that specified whether the SharePoint administrators group account had changed, and is maintained for backward compatibility.) </summary>
	/// <param name="guidVirtualServerId">A System.Guid that specifies the virtual server.</param>
	/// <param name="bAdminGroupChanged">true to indicate that the SharePoint administrators group account is changed; otherwise, false.</param>
	[Obsolete("SPGlobalAdmin.RefreshConfigCacheOnRemoteServers() is obsolete.  The configuration cache is now refreshed automatically by the timer service.", false)]
	public void RefreshConfigCacheOnRemoteServers(Guid guidVirtualServerId, bool bAdminGroupChanged)
	{
	}

	/// <summary>Obsolete. In Windows SharePoint Services 2.0, the IsCurrentUserGlobalAdmin method returned a Boolean value that indicated whether the current user is a member of the local administrators group for the computer running Windows SharePoint Services, and is maintained for backward compatibility.</summary>
	/// <returns>true if the current user is a member of the local administrators group; otherwise, false.</returns>
	public bool IsCurrentUserMachineAdmin()
	{
		if (SPSecurity.AuthenticationMode == AuthenticationMode.Windows)
		{
			return Request.IsCurrentUserMachineAdmin();
		}
		return false;
	}

	/// <summary>In Windows SharePoint Services 2.0, the IsCurrentUserGlobalAdmin method returned a Boolean value that indicated whether the current user is a member of the SharePoint administrators group account in the Windows SharePoint Services deployment, and is maintained for backward compatibility.</summary>
	/// <returns>true if the current user is a global administrator; otherwise, false.</returns>
	[Obsolete("This method is no longer necessary.", false)]
	public bool IsCurrentUserGlobalAdmin()
	{
		return SPFarm.Local.CurrentUserIsAdministrator();
	}

	/// <summary>In Windows SharePoint Services 2.0, the Close method closed the global administration object and is maintained for backward compatibility. </summary>
	[Obsolete("This method is no longer necessary.", false)]
	public void Close()
	{
		if (m_Request != null)
		{
			m_Request.Dispose();
		}
	}

	/// <summary>In Windows SharePoint Services 2.0, the Dispose method was used to release all unmanaged resources used by the global administration object, and is maintained for backward compatibility.</summary>
	[Obsolete("This method is no longer necessary.", false)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		Close();
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplication.UpdateMailSettings(System.String,System.String,System.String,System.Int32)" /> method of the <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationWebApplication" /> class to update default mail settings instead. (In Windows SharePoint Services 2.0 the UpdateMailSettings method updated the default e-mail settings in the configuration database with the specified values, and is maintained for backward compatibility.)</summary>
	/// <param name="strOutboundSMTPServer">A string that identifies the Simple Mail Transfer Protocol (SMTP) server for outbound mail.</param>
	/// <param name="strFromAddress">A string that contains the From address for the server.</param>
	/// <param name="strReplyToAddress">A string that contains the Reply To address for the server.</param>
	/// <param name="nCodePage">An integer that specifies the language code page to use for e-mail messages.</param>
	[Obsolete("Default mail settings are now updated through SPAdministrationWebApplication.Local.UpdateMailSettings().", false)]
	public void UpdateMailSettings(string strOutboundSMTPServer, string strFromAddress, string strReplyToAddress, int nCodePage)
	{
		UpdateMailSettings(strOutboundSMTPServer, strFromAddress, strReplyToAddress, nCodePage, OutboundMailEnableSsl, OutboundMailPort);
	}

	internal void UpdateMailSettings(string strOutboundSMTPServer, string strFromAddress, string strReplyToAddress, int nCodePage, bool? bOutboundSMTPServerEnableSsl, int nOutboundSMTPServerPortNumber)
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		if (local == null)
		{
			throw new InvalidOperationException(SPResource.GetString("AdminVSCreatedInNullFarm"));
		}
		local.UpdateMailSettings(strOutboundSMTPServer, strFromAddress, strReplyToAddress, nCodePage, bOutboundSMTPServerEnableSsl, nOutboundSMTPServerPortNumber);
	}
}
