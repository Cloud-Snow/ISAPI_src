using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Manages details about a content deployment job.</summary>
[Guid("DEA1378B-1B52-4a63-A7B9-07FDC5273A41")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentConfiguration : SPPersistedObject
{
	private const bool DefaultAcceptIncomingJobsSetting = false;

	private const bool DefaultRequireSecureConnectionSetting = true;

	private const uint DefaultReportsPerJobSetting = 20u;

	private const string DefaultTempSubFolderName = "ContentDeployment";

	private const bool BlockMultipleJobsPerPathDefault = true;

	private const bool DefaultEnableSourceStatusCheck = true;

	[Persisted]
	private bool requiresSecureConnection;

	[Persisted]
	private bool acceptIncomingJobs;

	[Persisted]
	private string temporaryFolder;

	[Persisted]
	private string importWebServer;

	private bool importWebServerChanged;

	[Persisted]
	private string exportWebServer;

	private bool exportWebServerChanged;

	[Persisted]
	private uint defaultReportsPerJob;

	[Persisted]
	private int remotePollingInterval = 10;

	[Persisted]
	private int remoteTimeout = 600;

	[Persisted]
	private int fileMaxSize = 10;

	[Persisted]
	private bool blockUntilNoJobs;

	[Persisted]
	private bool enableSourceStatusCheck;

	internal static string SettingsPageUrl
	{
		get
		{
			Uri responseUri = SPAdministrationWebApplication.Local.GetResponseUri(SPUrlZone.Default);
			Uri uri = new Uri(responseUri, "_admin/DeploymentSettings.aspx");
			return uri.ToString();
		}
	}

	private static string DefaultTemporaryFolderSetting => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "ContentDeployment");

	/// <summary>Gets or sets the value that determines whether the server accepts incoming content deployment Web service requests.</summary>
	public bool AcceptIncomingJobs
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return acceptIncomingJobs;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			acceptIncomingJobs = value;
		}
	}

	/// <summary>Gets or sets a value that determines whether the server requires secure communication.</summary>
	public bool RequiresSecureConnection
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return requiresSecureConnection;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			requiresSecureConnection = value;
		}
	}

	/// <summary>Gets or sets a value that determines the temporary local or remote folder to use for the content deployment jobs.</summary>
	public string TemporaryFolder
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return temporaryFolder;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			CommonUtilities.ConfirmNotNullOrEmpty(value, "TemporaryFolder");
			temporaryFolder = value;
		}
	}

	/// <summary>Gets or sets the designated front-end Web server to use for the content deployment Web Service import operations.</summary>
	public string ImportWebServer
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return importWebServer;
		}
		set
		{
			Uri responseUri = SPAdministrationWebApplication.Local.GetResponseUri(SPUrlZone.Default);
			CmsSecurityUtilities.EnsureFarmAdministrator();
			CommonUtilities.ConfirmNotNullOrEmpty(value, "ImportWebServer");
			if (null == new SPServer(value))
			{
				throw new ArgumentException(Resources.GetFormattedString("CDErrorConfigImportServerDoesNotExist", SPHttpUtility.HtmlEncode(value), SPHttpUtility.HtmlEncode(responseUri.ToString()), CommonUtilities.GetUrlDisplayLink(SettingsPageUrl, Resources.GetString("CDSettingsPageTitle"))));
			}
			if (string.Compare(importWebServer, value, StringComparison.OrdinalIgnoreCase) != 0)
			{
				importWebServerChanged = true;
			}
			importWebServer = value;
		}
	}

	/// <summary>Gets or sets the designated front-end Web server to use for the content deployment Web service export operations.</summary>
	public string ExportWebServer
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return exportWebServer;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			CommonUtilities.ConfirmNotNullOrEmpty(value, "ExportWebServer");
			if (null == new SPServer(value))
			{
				throw new ArgumentException(Resources.GetFormattedString("CDErrorConfigExportServerDoesNotExist", value));
			}
			if (string.Compare(exportWebServer, value, StringComparison.OrdinalIgnoreCase) != 0)
			{
				exportWebServerChanged = true;
			}
			exportWebServer = value;
		}
	}

	/// <summary>Gets or sets the value that determines the number of reports to retain for the content deployment jobs.</summary>
	public uint DefaultReportsPerJob
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return defaultReportsPerJob;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			if (value == 0 || value > 999)
			{
				throw new ArgumentOutOfRangeException("DefaultReportsPerJob", Resources.GetString("CDErrorOutOfRangeNumberOfJobsReports"));
			}
			defaultReportsPerJob = value;
		}
	}

	/// <summary>Gets or sets the time interval between pings for RemoteImport status. </summary>
	/// <returns>The value is expressed in seconds.</returns>
	public int RemotePollingInterval
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return remotePollingInterval;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			remotePollingInterval = value;
		}
	}

	/// <summary>Gets or sets the remote import timeout. </summary>
	/// <returns>The value is expressed in seconds.</returns>
	public int RemoteTimeout
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return remoteTimeout;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			remoteTimeout = value;
		}
	}

	/// <summary>Gets or sets file chunk size. </summary>
	/// <returns>The value is expressed in megabytes (MB). The default value is 10 MB.</returns>
	public int FileMaxSize
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return fileMaxSize;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			fileMaxSize = value;
		}
	}

	public bool BlockMultipleJobsPerPath
	{
		get
		{
			return blockUntilNoJobs;
		}
		set
		{
			blockUntilNoJobs = value;
		}
	}

	public bool EnableSourceStatusCheck
	{
		get
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			return enableSourceStatusCheck;
		}
		set
		{
			CmsSecurityUtilities.EnsureFarmAdministrator();
			enableSourceStatusCheck = value;
		}
	}

	internal SPServer ImportSPServer
	{
		get
		{
			SPFarm local = SPFarm.Local;
			SPServerCollection servers = local.Servers;
			return servers.GetValue<SPServer>(ImportWebServer);
		}
	}

	internal SPServer ExportSPServer
	{
		get
		{
			SPFarm local = SPFarm.Local;
			SPServerCollection servers = local.Servers;
			return servers.GetValue<SPServer>(ExportWebServer);
		}
	}

	internal string AdminServerUrl
	{
		get
		{
			Uri responseUri = SPAdministrationWebApplication.Local.GetResponseUri(SPUrlZone.Default);
			if (null == new SPServer(ImportWebServer))
			{
				throw new ContentDeploymentException(Resources.GetFormattedString("CDErrorConfigImportServerDoesNotExist", SPHttpUtility.HtmlEncode(ImportWebServer), SPHttpUtility.HtmlEncode(responseUri.ToString()), CommonUtilities.GetUrlDisplayLink(SettingsPageUrl, Resources.GetString("CDSettingsPageTitle"))));
			}
			IPHostEntry iPHostEntry = null;
			try
			{
				iPHostEntry = Dns.GetHostEntry(ImportWebServer);
			}
			catch (SocketException ex)
			{
				ULS.SendTraceTag(959736433u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Unable to resolve host-name for RemoteImportServer: {0}, Exception: {1}", ImportWebServer, ex.ToString());
				iPHostEntry = null;
			}
			string text = null;
			UriBuilder uriBuilder = new UriBuilder(host: (iPHostEntry != null && !string.IsNullOrEmpty(iPHostEntry.HostName)) ? iPHostEntry.HostName : ImportWebServer, scheme: responseUri.Scheme, port: responseUri.Port, pathValue: responseUri.PathAndQuery);
			string text2 = uriBuilder.Uri.ToString();
			ULS.SendTraceTag(959736434u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "get_AdminServerUrl() returned RemoteImportServerUrl: {0}, RemoteImportServer: {1}", text2, ImportWebServer);
			return text2;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ContentDeploymentConfiguration()
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
	}

	private ContentDeploymentConfiguration(string name, SPPersistedObject parent)
		: base(name, parent)
	{
		acceptIncomingJobs = false;
		requiresSecureConnection = true;
		defaultReportsPerJob = 20u;
		temporaryFolder = DefaultTemporaryFolderSetting;
		blockUntilNoJobs = true;
		enableSourceStatusCheck = true;
		SPTimerService timerService = SPFarm.Local.TimerService;
		if (timerService != null)
		{
			bool flag = false;
			foreach (SPServiceInstance instance in timerService.Instances)
			{
				if (instance != null && instance.Server != null && instance.Status == SPObjectStatus.Online && !string.IsNullOrEmpty(instance.Server.Name))
				{
					importWebServer = instance.Server.Name;
					exportWebServer = instance.Server.Name;
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(963326265u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "Failed to find a web server for content deployment settings");
			}
		}
		else
		{
			ULS.SendTraceTag(963326305u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "Failed to find the Timer Service for content deployment settings");
		}
	}

	/// <summary>Retrieves and returns the singleton content deployment configuration object.</summary>
	public static ContentDeploymentConfiguration GetInstance()
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ContentDeploymentConfigurationCollection contentDeploymentConfigurationCollection = new ContentDeploymentConfigurationCollection();
		ContentDeploymentConfiguration contentDeploymentConfiguration = contentDeploymentConfigurationCollection.GetValue<ContentDeploymentConfiguration>("ContentDeploymentConfiguration");
		if (null == contentDeploymentConfiguration)
		{
			contentDeploymentConfiguration = new ContentDeploymentConfiguration("ContentDeploymentConfiguration", Store.GetAdminWssService());
		}
		return contentDeploymentConfiguration;
	}

	/// <summary>Updates the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentConfiguration" /> object.</summary>
	public override void Update()
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		try
		{
			ContentDeploymentJob.EnsureFolder(TemporaryFolder);
		}
		catch (Exception ex)
		{
			throw new ContentDeploymentException(Resources.GetFormattedString("CDConfigErrorTempFolderDoesNotExist", TemporaryFolder) + Environment.NewLine + ex.Message, ex);
		}
		base.Update();
		if (!exportWebServerChanged && !importWebServerChanged)
		{
			return;
		}
		foreach (ContentDeploymentJob allJob in ContentDeploymentJob.GetAllJobs())
		{
			if (exportWebServerChanged && allJob.JobType == ContentDeploymentJobType.ServerToServer)
			{
				allJob.RecreateTimerJob(ExportSPServer);
			}
			else if (importWebServerChanged && allJob.JobType == ContentDeploymentJobType.RemoteImport)
			{
				allJob.RecreateTimerJob(ImportSPServer);
			}
		}
		exportWebServerChanged = false;
		importWebServerChanged = false;
	}

	public static ContentDeploymentSourceError[] CheckSourceStatus(Uri siteUrl, int maxErrors)
	{
		if (siteUrl == null)
		{
			throw new ArgumentNullException("siteUrl");
		}
		CmsSecurityUtilities.EnsureFarmAdministrator();
		using SPSite site = new SPSite(siteUrl.AbsoluteUri);
		return ContentDeploymentSourceStatus.CheckSourceStatus(site, maxErrors);
	}
}
