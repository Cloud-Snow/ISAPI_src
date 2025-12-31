using System;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Creates an <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object, providing default settings for all the required values and allowing the caller to change only those properties that need values that are different from the default.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPWebApplicationBuilder
{
	private SPFarm m_Farm;

	private bool m_AutomaticallyResetDefaultsAfterCreation = true;

	private SPWebService m_WebService;

	private Guid m_Id;

	private bool m_DefaultZoneUriCustomized;

	private Uri m_DefaultZoneUri;

	private string m_ApplicationPoolId;

	private IdentityType m_IdentityType;

	private SPManagedAccount m_ManagedAccount;

	private string m_ApplicationPoolUsername;

	private SecureString m_ApplicationPoolPassword;

	private string m_ServerComment;

	private string m_HostHeader;

	private int m_Port;

	private bool m_AllowAnonymousAccess;

	private DirectoryInfo m_RootDirectory;

	private bool m_UseNTLMExclusively;

	private bool m_UseSecureSocketsLayer;

	private bool m_CreateNewDatabase;

	private string m_DatabaseServer;

	private string m_DatabaseName;

	private string m_DatabaseUsername;

	private string m_DatabasePassword;

	private SPSearchServiceInstance m_SearchServiceInstance;

	/// <summary>Gets or sets a Boolean value that specifies whether to reset the default values after the <see cref="M:Microsoft.SharePoint.Administration.SPWebApplicationBuilder.Create" /> method is called.</summary>
	/// <returns>true if the default values should be reset; otherwise, false. The default value is true.</returns>
	public bool AutomaticallyResetDefaultsAfterCreation
	{
		get
		{
			return m_AutomaticallyResetDefaultsAfterCreation;
		}
		set
		{
			m_AutomaticallyResetDefaultsAfterCreation = value;
		}
	}

	/// <summary>Gets or sets the parent Web service for the Web application.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> object that represents the Web service.</returns>
	public SPWebService WebService
	{
		get
		{
			return m_WebService;
		}
		set
		{
			m_WebService = value;
		}
	}

	/// <summary>Gets or sets the ID of the Web application.</summary>
	/// <returns>A string that contains a GUID that identifies the Web application.</returns>
	public Guid Id
	{
		get
		{
			return m_Id;
		}
		set
		{
			m_Id = value;
		}
	}

	/// <summary>Gets or sets the load-balanced URI to use for the default zone.</summary>
	/// <returns>A System.Uri that represents the URI.</returns>
	public Uri DefaultZoneUri
	{
		get
		{
			return m_DefaultZoneUri;
		}
		set
		{
			m_DefaultZoneUri = value;
			m_DefaultZoneUriCustomized = true;
		}
	}

	/// <summary>Gets or sets the ID of the new or existing application pool.</summary>
	/// <returns>A string that contains the GUID that identifies the application pool.</returns>
	public string ApplicationPoolId
	{
		get
		{
			return m_ApplicationPoolId;
		}
		set
		{
			m_ApplicationPoolId = value;
		}
	}

	/// <summary>Gets or sets the process identity type of the application pool that is used by the Web application.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.IdentityType" /> value that specifies the process identity type.</returns>
	public IdentityType IdentityType
	{
		get
		{
			return m_IdentityType;
		}
		set
		{
			m_IdentityType = value;
		}
	}

	public SPManagedAccount ManagedAccount
	{
		get
		{
			return m_ManagedAccount;
		}
		set
		{
			m_ManagedAccount = value;
		}
	}

	/// <summary>Gets or sets the user name for the new application pool that is used by the Web application.</summary>
	/// <returns>A string that contains the user name in the form "DOMAIN\UserAlias".</returns>
	public string ApplicationPoolUsername
	{
		get
		{
			return m_ApplicationPoolUsername;
		}
		set
		{
			m_ApplicationPoolUsername = value;
		}
	}

	/// <summary>Gets or sets the password for the new application pool that is used by the Web application.</summary>
	/// <returns>A System.Security.SecureString that specifies the password.</returns>
	public SecureString ApplicationPoolPassword
	{
		get
		{
			return m_ApplicationPoolPassword;
		}
		set
		{
			m_ApplicationPoolPassword = value;
		}
	}

	/// <summary>Gets or sets the server comment for a new or existing Web application.</summary>
	/// <returns>A string that contains the server comment.</returns>
	public string ServerComment
	{
		get
		{
			return m_ServerComment;
		}
		set
		{
			m_ServerComment = value;
		}
	}

	/// <summary>Gets or sets an optional Internet Information Services (IIS) host header for the new IIS Web site of the Web application.</summary>
	/// <returns>A string that contains the host header. The default value is null because IIS is configured to serve all unassigned IP addresses by default.</returns>
	public string HostHeader
	{
		get
		{
			return m_HostHeader;
		}
		set
		{
			m_HostHeader = value;
			ResetUri();
		}
	}

	/// <summary>Gets or sets the port of the new Web application.</summary>
	/// <returns>A 32-bit integer that specifies a unique port number.</returns>
	public int Port
	{
		get
		{
			return m_Port;
		}
		set
		{
			m_Port = value;
			ResetUri();
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the new Web application allows anonymous access.</summary>
	/// <returns>true if anonymous access is allowed; otherwise, false. The default value is false.</returns>
	public bool AllowAnonymousAccess
	{
		get
		{
			return m_AllowAnonymousAccess;
		}
		set
		{
			m_AllowAnonymousAccess = value;
		}
	}

	/// <summary>Gets or sets the file system directory in which to install static files such as Web.config for the new Web application.</summary>
	/// <returns>A System.IO.DirectoryInfo object that specifies the file system directory.</returns>
	public DirectoryInfo RootDirectory
	{
		get
		{
			return m_RootDirectory;
		}
		set
		{
			m_RootDirectory = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the new Internet Information Services (IIS) Web site that hosts the Web application is configured to use only NT LAN Manager (NTLM) for authentication and therefore that Kerberos authentication is disabled.</summary>
	/// <returns>true if the Web application should be configured to use NTLM for authentication; otherwise, false. The default value is false.</returns>
	public bool UseNTLMExclusively
	{
		get
		{
			return m_UseNTLMExclusively;
		}
		set
		{
			m_UseNTLMExclusively = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the new Internet Information Services (IIS) Web site that hosts the Web application is configured to use SSL.</summary>
	/// <returns>true to configure the IIS Web site to use SSL; otherwise, false. The default value is false.</returns>
	public bool UseSecureSocketsLayer
	{
		get
		{
			return m_UseSecureSocketsLayer;
		}
		set
		{
			m_UseSecureSocketsLayer = value;
			ResetUri();
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to create a new content database for the Web application.</summary>
	/// <returns>true if a new content database should be created; otherwise, false. The default value is true.</returns>
	public bool CreateNewDatabase
	{
		get
		{
			return m_CreateNewDatabase;
		}
		set
		{
			m_CreateNewDatabase = value;
		}
	}

	/// <summary>Gets or sets the database server name and instance to be used for a new content database.</summary>
	/// <returns>A string that contains the name of the database server.</returns>
	public string DatabaseServer
	{
		get
		{
			return m_DatabaseServer;
		}
		set
		{
			m_DatabaseServer = value;
		}
	}

	/// <summary>Gets or sets the name to be used for a new content database.</summary>
	/// <returns>A string that contains the name of the new content database.</returns>
	public string DatabaseName
	{
		get
		{
			return m_DatabaseName;
		}
		set
		{
			m_DatabaseName = value;
		}
	}

	/// <summary>Gets or sets the SQL authentication user name to be used for a new content database.</summary>
	public string DatabaseUsername
	{
		get
		{
			return m_DatabaseUsername;
		}
		set
		{
			m_DatabaseUsername = value;
		}
	}

	/// <summary>Gets or sets the SQL authentication password to be used for a new content database.</summary>
	/// <returns>A string that contains the database password.</returns>
	public string DatabasePassword
	{
		get
		{
			return m_DatabasePassword;
		}
		set
		{
			m_DatabasePassword = value;
		}
	}

	/// <summary>Gets or sets the search service instance that is used to crawl the new content database.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Search.Administration.SPSearchServiceInstance" /> object that represents the search service instance.</returns>
	public SPSearchServiceInstance SearchServiceInstance
	{
		get
		{
			return m_SearchServiceInstance;
		}
		set
		{
			m_SearchServiceInstance = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationBuilder" /> class using the default Web application settings.</summary>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm in which to create the Web application.</param>
	public SPWebApplicationBuilder(SPFarm farm)
	{
		if (farm == null)
		{
			throw new ArgumentNullException();
		}
		m_Farm = farm;
		ResetDefaults();
	}

	/// <summary>Creates a new Web application using the settings that have been provided to this builder.</summary>
	public SPWebApplication Create()
	{
		SPWebApplication result;
		if (null != ManagedAccount)
		{
			SPProcessAccount processAccount = new SPProcessAccount(ManagedAccount);
			result = SPWebApplication.CreateDefaultInstance(WebService, Id, ApplicationPoolId, processAccount, ServerComment, UseSecureSocketsLayer, HostHeader, Port, AllowAnonymousAccess, RootDirectory, DefaultZoneUri, UseNTLMExclusively, CreateNewDatabase, DatabaseServer, DatabaseName, DatabaseUsername, DatabasePassword, SearchServiceInstance, autoActivateFeatures: true);
		}
		else
		{
			result = SPWebApplication.CreateDefaultInstance(WebService, Id, ApplicationPoolId, IdentityType, ApplicationPoolUsername, ApplicationPoolPassword, ServerComment, UseSecureSocketsLayer, HostHeader, Port, AllowAnonymousAccess, RootDirectory, DefaultZoneUri, UseNTLMExclusively, CreateNewDatabase, DatabaseServer, DatabaseName, DatabaseUsername, DatabasePassword, SearchServiceInstance, autoActivateFeatures: true);
		}
		if (AutomaticallyResetDefaultsAfterCreation)
		{
			ResetDefaults();
		}
		return result;
	}

	/// <summary>Initializes all values with the best defaults that Windows SharePoint Services can determine.</summary>
	public void ResetDefaults()
	{
		m_Port = SPGlobalAdmin.GenerateRandomPort();
		m_HostHeader = string.Empty;
		string text = (m_ServerComment = string.Format(CultureInfo.InvariantCulture, SPConstants.SharePointDefaultWebAppName, new object[2] { m_HostHeader, m_Port }));
		m_AllowAnonymousAccess = false;
		m_RootDirectory = new DirectoryInfo(SPAdministrationServiceUtilities.VdirPath + m_HostHeader + m_Port);
		m_UseNTLMExclusively = false;
		m_UseSecureSocketsLayer = false;
		m_DefaultZoneUriCustomized = false;
		m_WebService = m_Farm.Services.GetValue<SPWebService>();
		m_Id = Guid.NewGuid();
		ResetUri();
		m_ApplicationPoolId = text;
		m_IdentityType = IdentityType.NetworkService;
		m_ApplicationPoolUsername = null;
		m_ApplicationPoolPassword = null;
		m_CreateNewDatabase = true;
		m_DatabaseServer = SPSqlConnectionString.GetNormalizedDataSource(m_WebService.DefaultDatabaseInstance.Server.Name, m_WebService.DefaultDatabaseInstance.Instance);
		m_DatabaseName = text;
		m_DatabaseUsername = m_WebService.DefaultDatabaseUsername;
		m_DatabasePassword = m_WebService.DefaultDatabasePassword;
		SearchServiceInstance = FindAvailableSearchServiceInstance();
	}

	private void ResetUri()
	{
		if (!m_DefaultZoneUriCustomized)
		{
			UriBuilder uriBuilder = new UriBuilder();
			uriBuilder.Scheme = (m_UseSecureSocketsLayer ? Uri.UriSchemeHttps : Uri.UriSchemeHttp);
			uriBuilder.Host = (string.IsNullOrEmpty(m_HostHeader) ? Environment.MachineName : m_HostHeader);
			uriBuilder.Port = m_Port;
			m_DefaultZoneUri = uriBuilder.Uri;
		}
	}

	private SPSearchServiceInstance FindAvailableSearchServiceInstance()
	{
		SPSearchService value = m_Farm.Services.GetValue<SPSearchService>("SPSearch4");
		if (value != null)
		{
			SPServiceInstanceDependencyCollection instances = value.Instances;
			foreach (SPServiceInstance item in instances)
			{
				if (!(item as SPSearchServiceInstance == null) && item.Status == SPObjectStatus.Online)
				{
					return (SPSearchServiceInstance)item;
				}
			}
		}
		return null;
	}
}
