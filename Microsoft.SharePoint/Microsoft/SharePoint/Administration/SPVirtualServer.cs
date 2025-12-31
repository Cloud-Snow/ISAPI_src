using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Obsolete. Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class or the <see cref="T:Microsoft.SharePoint.Administration.SPIisSettings" /> class instead. (In Windows SharePoint Services 2.0, the SPVirtualServer class represented the top-level object for a virtual server in Windows SharePoint Services, and is maintained for backward compatibility.)</summary>
[Obsolete("Use SPWebApplication or SPIisSettings instead.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPVirtualServer
{
	private SPWebApplication m_Application;

	private SPUrlZone m_Zone;

	private string m_Host;

	private int m_Port;

	private Uri m_Uri;

	private SPSiteCollection m_SiteCollection;

	private int m_InstanceId;

	private Guid m_Id;

	private string m_Description;

	private SPVirtualServerState m_State = SPVirtualServerState.NeedExtend;

	private string m_ApplicationPoolId;

	private string m_VrPath;

	private SPContentDatabaseCollection m_ContentDatabases;

	private bool m_PresenceEnabled;

	private Version m_Version;

	private static Version s_CurrentBuildVersion;

	private SPVirtualServerConfig m_Config;

	/// <summary>Obsolete. Gets the IIS Web site settings.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPIisSettings" /> object. </returns>
	public SPIisSettings IisWebSiteSettings => Application.IisSettings[m_Zone];

	internal SPUrlZone Zone => m_Zone;

	private SPWebApplication Application
	{
		get
		{
			if (m_Application == null)
			{
				throw new SPException(SPResource.GetString("V_K2_INSTANCE_NOT_FOUND"));
			}
			return m_Application;
		}
		set
		{
			m_Application = value;
		}
	}

	/// <summary>Obsolete. Gets the Web application associated with the virtual server.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object. </returns>
	public SPWebApplication WebApplication => Application;

	/// <summary>Obsolete. Gets the host name for the virtual server. </summary>
	/// <returns>A string that contains the host name.</returns>
	public string HostName => m_Host;

	/// <summary>Obsolete. Gets the port number for the virtual server. </summary>
	/// <returns>A 32-bit integer that specifies the port number.</returns>
	public int Port => m_Port;

	/// <summary>Obsolete. Gets the URL for the virtual server. </summary>
	/// <returns>A uniform resource identifier (URI) that contains the URL.</returns>
	public Uri Url => m_Uri;

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.SPSecurity.CatchAccessDeniedException" /> property of the <see cref="T:Microsoft.SharePoint.SPSecurity" /> class instead. (In Windows SharePoint Services 2.0, the CatchAccessDeniedException class was used to get or set a Boolean value that specified whether to handle Access denied exceptions and require user authentication, and is maintained for backward compatibility.)</summary>
	/// <returns>true if access denied exceptions are handled and user authentication is required; otherwise, false.</returns>
	[Obsolete("Use SPSecurity.CatchAccessDeniedException instead")]
	public bool CatchAccessDeniedException
	{
		get
		{
			return SPSecurity.CatchAccessDeniedException;
		}
		set
		{
			SPSecurity.CatchAccessDeniedException = value;
		}
	}

	/// <summary>Obsolete. Gets the collection of all site collections on the virtual server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPSiteCollection" /> object that represents the site collections.</returns>
	public SPSiteCollection Sites => m_SiteCollection;

	/// <summary>Obsolete. Gets the configuration settings for the virtual server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServerConfig" /> object that contains the configuration settings.</returns>
	public SPVirtualServerConfig Config
	{
		get
		{
			if (m_Config == null)
			{
				m_Config = new SPVirtualServerConfig(this);
			}
			return m_Config;
		}
	}

	/// <summary>Obsolete. Gets the instance ID of Microsoft Internet Information Services (IIS). </summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public int IISInstanceId => m_InstanceId;

	/// <summary>Obsolete. Gets the GUID for the virtual server. </summary>
	/// <returns>The GUID for the virtual server.</returns>
	public Guid VirtualServerId => m_Id;

	/// <summary>Obsolete. Gets the description for the virtual server, which is displayed in the Microsoft Internet Information Services (IIS) management console. </summary>
	/// <returns>A string that contains the description.</returns>
	public string Description => m_Description;

	/// <summary>Obsolete. Gets a Boolean value that indicates whether online presence information is enabled on the virtual server. </summary>
	/// <returns>true if online presence information is displayed next to member names, and the Person Name smart tag appears when a user passes the pointer over a member name within a site on the virtual server; otherwise, false.</returns>
	public bool PresenceEnabled => Application.PresenceEnabled;

	/// <summary>Obsolete. Gets the version of Windows SharePoint Services that is installed on the virtual server.</summary>
	/// <returns>A System.Version object that represents the version.</returns>
	public Version Version => m_Version;

	/// <summary>Obsolete. Gets an <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServerState" /> value that represents the state of the virtual server.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServerState" /> value that specifies the state.</returns>
	public SPVirtualServerState State => m_State;

	/// <summary>Obsolete. Gets the ID of the application pool used in Microsoft Internet Information Services (IIS). </summary>
	/// <returns>A string that contains the application pool ID.</returns>
	public string ApplicationPoolId => m_ApplicationPoolId;

	internal string VrPath => m_VrPath;

	/// <summary>Obsolete. Gets the name of the Simple Mail Transfer Protocol (SMTP) server that is used for outbound e-mail. </summary>
	/// <returns>A string that contains the name of the SMTP server.</returns>
	public string OutboundSmtpServer
	{
		get
		{
			SPOutboundMailServiceInstance outboundMailServiceInstance = WebApplication.OutboundMailServiceInstance;
			if (outboundMailServiceInstance != null)
			{
				return outboundMailServiceInstance.Server.Address;
			}
			return null;
		}
	}

	/// <summary>Obsolete. Gets the From address used in e-mail for the server.</summary>
	/// <returns>A string that contains the From address.</returns>
	public string MailFromAddress => WebApplication.OutboundMailSenderAddress;

	/// <summary>Obsolete. Gets the To address used in e-mail for the server.</summary>
	/// <returns>A string that contains the To address.</returns>
	public string MailReplyToAddress => WebApplication.OutboundMailReplyToAddress;

	/// <summary>Obsolete. Gets the language code page that is used for e-mail messages. </summary>
	/// <returns>A 32-bit integer that specifies the code page.</returns>
	public int MailCodePage => WebApplication.OutboundMailCodePage;

	/// <summary>Obsolete. Gets the collection of content databases on the virtual server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabaseCollection" /> object that represents the content databases.</returns>
	public SPContentDatabaseCollection ContentDatabases => Application.ContentDatabases;

	internal SPVirtualServer(SPIisWebSite iisInstance)
	{
		InitializeIisComponents(iisInstance);
	}

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> class. </summary>
	/// <param name="application">An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that represents the Web application that is associated with the virtual server.</param>
	/// <param name="zone">An <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that specifies the zone.</param>
	public SPVirtualServer(SPWebApplication application, SPUrlZone zone)
	{
		SPIisWebSite.LookupByServerComment(application.IisSettings[zone].ServerComment, out var instanceId);
		using (SPIisWebSite iisInstance = new SPIisWebSite(instanceId))
		{
			InitializeIisComponents(iisInstance);
		}
		InitializeApplicationComponents(application, zone);
	}

	internal SPVirtualServer(SPWebApplication application, SPUrlZone zone, SPIisWebSite iisInstance)
	{
		InitializeIisComponents(iisInstance);
		InitializeApplicationComponents(application, zone);
	}

	private void InitializeIisComponents(SPIisWebSite iisInstance)
	{
		m_InstanceId = iisInstance.InstanceId;
		m_Description = iisInstance.ServerComment;
		using (SPIisVirtualDirectory sPIisVirtualDirectory = iisInstance.RootVirtualDirectory)
		{
			if (sPIisVirtualDirectory != null)
			{
				m_ApplicationPoolId = sPIisVirtualDirectory.ApplicationPoolId;
				DirectoryInfo path = sPIisVirtualDirectory.Path;
				if (path != null)
				{
					m_VrPath = path.ToString();
					if (File.Exists(path.ToString() + "\\_vti_pvt\\services.cnf"))
					{
						m_State = SPVirtualServerState.NotAdministrable;
					}
				}
			}
		}
		string[] array = null;
		string text = Uri.UriSchemeHttp;
		if (iisInstance.ServerBindings.Length == 0 && iisInstance.SecureBindings.Length == 0)
		{
			m_State = SPVirtualServerState.NotAdministrable;
		}
		else if (iisInstance.ServerBindings.Length == 0)
		{
			array = iisInstance.SecureBindings[0].Split(':');
			text = Uri.UriSchemeHttps;
		}
		else if (iisInstance.SecureBindings.Length != 0)
		{
			array = iisInstance.ServerBindings[0].Split(':');
		}
		if (array != null)
		{
			m_Port = int.Parse(array[1], NumberFormatInfo.InvariantInfo);
			m_Host = array[2];
			if (m_Host == string.Empty)
			{
				m_Host = array[0];
			}
			if (m_Host == string.Empty)
			{
				m_Host = Environment.MachineName;
			}
		}
		else
		{
			if (iisInstance.ServerBindings.Length != 0)
			{
				array = iisInstance.ServerBindings[0].Split(':');
				try
				{
					m_Port = int.Parse(array[1], NumberFormatInfo.InvariantInfo);
				}
				catch
				{
					m_Port = 80;
				}
			}
			else
			{
				m_Port = 80;
			}
			m_Host = Environment.MachineName;
		}
		m_Uri = new Uri(string.Format(CultureInfo.InstalledUICulture, "{0}://{1}:{2}", new object[3] { text, m_Host, m_Port }));
	}

	internal void InitializeApplicationComponents(SPWebApplication application, SPUrlZone zone)
	{
		Application = application;
		m_Zone = zone;
		m_SiteCollection = new SPSiteCollection(application, zone);
		m_Id = application.Id;
		m_ApplicationPoolId = application.ApplicationPool.Name;
		m_ContentDatabases = application.ContentDatabases;
		m_PresenceEnabled = application.PresenceEnabled;
		m_Uri = application.GetResponseUri(zone);
		m_Version = SPProvisioningAssistant.GetVersionOnIisWebSite(IISInstanceId);
		if (Version == GetCurrentBuildVersion())
		{
			m_State = SPVirtualServerState.Ready;
		}
		else
		{
			m_State = SPVirtualServerState.NeedUpgrade;
		}
	}

	/// <summary>Obsolete. Returns the collection of site templates for the server that is specified by the locale ID (LCID). </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebTemplateCollection" /> object that represents the site templates.</returns>
	/// <param name="LCID">An unsigned 32-bit integer that specifies the LCID of the server.</param>
	public SPWebTemplateCollection GetWebTemplates(uint LCID)
	{
		string webTemplates;
		using (SPRequest sPRequest = SPFarm.RequestNoAuth)
		{
			webTemplates = sPRequest.GetWebTemplates(LCID, 15);
		}
		SPWebTemplateCollection sPWebTemplateCollection = new SPWebTemplateCollection(webTemplates, LCID);
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			throw new SPException(SPResource.GetString("DoesNotSupportWebTemplate"));
		}
		foreach (SPPersistedCustomWebTemplate galleryCustomTemplate in contentService.GalleryCustomTemplates)
		{
			if (galleryCustomTemplate.LocaleId == LCID)
			{
				sPWebTemplateCollection.Add(new SPCustomWebTemplate(galleryCustomTemplate));
			}
		}
		SQM.SetDpValue(SQMDP.DATAID_WEBTEMPLATEDEFINITIONS, Convert.ToUInt32(sPWebTemplateCollection.Count));
		return sPWebTemplateCollection;
	}

	/// <summary>Obsolete. Converts the server-relative URL of a site to a full URL that includes the name of the server.</summary>
	/// <returns>A string that contains the full URL (for example, http://Server_Name/sites/Site_Name).</returns>
	/// <param name="strUrl">A string that contains the server-relative URL of a site (for example, /sites/).</param>
	public string MakeFullUrl(string strUrl)
	{
		return Application.GetResponseUri(m_Zone, strUrl).ToString();
	}

	/// <summary>Obsolete. Updates settings on the SMTP server that are used for e-mail on the virtual server. </summary>
	/// <param name="strOutboundSMTPServer">A string that specifies the SMTP server to use for outbound e-mail.</param>
	/// <param name="strFromAddress">A string that contains the From address that is used for e-mail from the server.</param>
	/// <param name="strReplyToAddress">A string that contains the Reply To address that is used for e-mail to the server.</param>
	/// <param name="nCodePage">A 32-bit integer that specifies the language code page that is used for e-mail.</param>
	public void UpdateMailSettings(string strOutboundSMTPServer, string strFromAddress, string strReplyToAddress, int nCodePage)
	{
		WebApplication.UpdateMailSettings(strOutboundSMTPServer, strFromAddress, strReplyToAddress, nCodePage);
	}

	/// <summary>Obsolete. Use members of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class or the <see cref="T:Microsoft.SharePoint.Administration.SPIisSettings" /> class instead. (In Windows SharePoint Services 2.0, the UpgradeVirtualServer method upgraded the virtual server, and is maintained for backward compatibility.)</summary>
	/// <param name="bForceUpgrade">true if an upgrade is forced; otherwise, false.</param>
	[Obsolete("UpgradeVirtualServer() is a deprecated method")]
	public void UpgradeVirtualServer(bool bForceUpgrade)
	{
		WebApplication.Upgrade();
	}

	private static Version GetCurrentBuildVersion()
	{
		if (s_CurrentBuildVersion == null)
		{
			string pbstrVersion;
			using (SPRequest sPRequest = SPFarm.Request)
			{
				sPRequest.GetSTSVersion(out pbstrVersion);
			}
			s_CurrentBuildVersion = new Version(pbstrVersion);
		}
		return s_CurrentBuildVersion;
	}
}
