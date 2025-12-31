using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Security.Principal;
using System.ServiceModel;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using BihConsumerInterop;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.CoreServices.Tools.Management.SystemController;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.MSSITLB;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.Office.Server.Security;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class SearchApi
{
	protected enum Mode
	{
		Regular,
		Admin,
		Local,
		Server,
		Settings,
		Native
	}

	internal sealed class CrawlStoreInfo
	{
		public Guid id;

		public string name;

		public CrawlStoreInfo(Guid id, string name)
		{
			this.id = id;
			this.name = name;
		}
	}

	internal sealed class LinksStoreInfo
	{
		public Guid id;

		public string name;

		public LinksStoreInfo(Guid id, string name)
		{
			this.id = id;
			this.name = name;
		}
	}

	internal sealed class AnalyticsReportingStoreInfo
	{
		public Guid id;

		public string name;

		public AnalyticsReportingStoreInfo(Guid id, string name)
		{
			this.id = id;
			this.name = name;
		}
	}

	internal enum CrawlComponentState
	{
		Uninitialized = 0,
		Ready = 1,
		Disabled = 3,
		Remount = 4,
		Inactive = 5,
		DisableForRemove = 6
	}

	internal class CrawlComponentInfo
	{
		public Guid id;

		public int number;

		public string serverName;

		public Guid serverId;

		public string localStoragePath;

		public bool master;

		public CrawlComponentState desiredState;

		public DateTime desiredStateSetTime;

		public CrawlComponentState state;

		public int scopeCompilationId;

		public DateTime reportTime;
	}

	internal class AdminComponentInfo
	{
		public string desiredServerName;

		public Guid desiredServerId;

		public string desiredLocalStoragePath;

		public DateTime desiredServerNameSetTime;

		public string serverName;

		public Guid serverId;

		public string localStoragePath;

		public bool settingsInRegistry;
	}

	internal class TopologyInfo
	{
		public AdminComponentInfo adminComponent;
	}

	internal class CommandInfo
	{
		public long id;

		public string objectName;

		public string description;

		public DateTime createdUtcTime;

		public bool completed;

		public DateTime completedUtcTime;
	}

	public enum TopologyActivationActionState
	{
		NotStarted,
		InProgress,
		Finished,
		Aborted
	}

	public class TopologyActivationActionInfo
	{
		public int id;

		public string name;

		public Guid topologyId;

		public TopologyActivationActionState state;

		public DateTime? startedTime;

		public DateTime? finishedTime;
	}

	internal enum RefactoringTaskState
	{
		NotStarted,
		InProgress,
		Completed
	}

	public class RefactoringTaskInfo
	{
		public int id;

		public int actionId;

		public DateTime taskAssignedTime;

		public Guid sourceComponentId;

		public Guid destinationComponentId;

		public string taskType;

		public long currentDocId;

		public long endDocId;

		public int successfullyCopied;

		public int totalToCopy;

		public RefactoringTaskState taskState;

		public bool completed;
	}

	public enum RefactoringTaskBatchState
	{
		NotStarted,
		InProgress,
		Finished
	}

	public class RefactoringTaskBatchInfo
	{
		public int id;

		public int taskId;

		public long startDocId;

		public long endDocId;

		public int numOfDocs;

		public string serverName;

		public DateTime assignedTime;

		public RefactoringTaskBatchState state;

		public DateTime startedTime;

		public DateTime heartbeatTime;

		public DateTime finishedTime;

		public string lastErrorDescription;

		public DateTime lastErrorTime;

		public int errorCount;

		public int startHostId;

		public int endHostId;
	}

	internal delegate T CodeToRun<T>();

	private delegate void VoidCodeToRun();

	private class Database
	{
		private Microsoft.Office.Server.Search.Administration.SearchApi searchApi;

		private bool native;

		private string databaseConnectionString;

		private SqlConnection connection;

		private SqlSession session;

		private SqlConnection Connection
		{
			get
			{
				if (connection == null)
				{
					connection = new SqlConnection(databaseConnectionString);
					connection.Open();
				}
				return connection;
			}
		}

		private SqlSession Session
		{
			get
			{
				if (session == null)
				{
					session = new SqlSession(databaseConnectionString);
				}
				return session;
			}
		}

		public Database(Microsoft.Office.Server.Search.Administration.SearchApi searchApi, string databaseConnectionString)
		{
			this.searchApi = searchApi;
			native = searchApi.mode == Mode.Native;
			this.databaseConnectionString = databaseConnectionString;
		}

		public void Dispose()
		{
			if (connection != null)
			{
				connection.Dispose();
			}
			GC.SuppressFinalize(this);
		}

		public int ExecuteNonQuery(SqlCommand command)
		{
			if (searchApi.GetShouldLog(LogLevel.Trivial))
			{
				searchApi.LogTrivial("{0}", Microsoft.Office.Server.Search.Administration.SearchAdminUtils.MakeSqlTraceString(command));
			}
			if (native)
			{
				command.Connection = Connection;
				return command.ExecuteNonQuery();
			}
			return Session.ExecuteNonQuery(command);
		}

		public SqlDataReader ExecuteReader(SqlCommand command)
		{
			if (searchApi.GetShouldLog(LogLevel.Trivial))
			{
				searchApi.LogTrivial("{0}", Microsoft.Office.Server.Search.Administration.SearchAdminUtils.MakeSqlTraceString(command));
			}
			if (native)
			{
				command.Connection = Connection;
				return command.ExecuteReader();
			}
			return Session.ExecuteReader(command);
		}
	}

	private enum LogLevel
	{
		Error,
		Major,
		Regular,
		Trivial
	}

	private const int sqlReaderTimeOut = 86400;

	private static string ProjectName = "Portal_Content";

	private static readonly string FastConnectorPropertyNamePrefix = "FastConnector";

	private string applicationName;

	private SearchServiceApplication application;

	private SearchServiceInstance searchServiceInstance;

	private SPServer server;

	private Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService searchApplicationWebServiceProxy;

	private int versionStamp = -1;

	protected Mode mode;

	private Database searchAdminDatabase;

	private string logPrefix;

	private LogLevel nativeLoggingLevel;

	private IGatherManagerAdmin3 admin;

	private IGatherApplications2 apps;

	private IGatherApplication2 app;

	private IGatherProjectAdmin4 project;

	private static BihConsumerInterop.BihConsumerRetail bihConsumer = new BihConsumerInterop.BihConsumerRetail("", "SearchApi");

	internal virtual int Version => versionStamp;

	internal bool IsReady
	{
		get
		{
			if (SearchService.Service.SearchApplications.IsEmpty || mode == Mode.Server)
			{
				return false;
			}
			try
			{
				bool flag = App != null;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684695353u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "SearchApi.IsReady: this.App is not ready and throws KeyNotFoundException: '{0}'.", ex.Message);
				return false;
			}
			return true;
		}
	}

	internal SearchServiceApplication Application => application;

	private Microsoft.Office.Server.Search.Administration.ISearchApplicationAdminWebService SearchApplicationWebServiceProxy
	{
		get
		{
			if (searchApplicationWebServiceProxy == null)
			{
				Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
				{
					searchApplicationWebServiceProxy = Microsoft.Office.Server.Search.Administration.SearchAdminWebService.GetApplicationProxy(application, server);
				});
			}
			return searchApplicationWebServiceProxy;
		}
	}

	private IGatherManagerAdmin3 Admin
	{
		get
		{
			if (admin == null)
			{
				admin = (IGatherManagerAdmin3)new CGatheringManagerClass();
				admin.IsSPF = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU();
			}
			return admin;
		}
	}

	private IGatherApplications2 Apps
	{
		get
		{
			if (apps == null)
			{
				apps = (IGatherApplications2)Admin.GatherApplications;
				if (apps == null)
				{
					ULS.SendTraceTag(1684695600u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': Unable to acquire IGatherApplications2 interface", applicationName);
					throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { applicationName }));
				}
			}
			return apps;
		}
	}

	private IGatherApplication2 App
	{
		get
		{
			if (app == null)
			{
				app = (IGatherApplication2)Apps[applicationName];
				if (app == null)
				{
					ULS.SendTraceTag(1684695601u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to find application '{0}'", applicationName);
					throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { applicationName }));
				}
			}
			return app;
		}
	}

	private IGatherProjectAdmin4 Project
	{
		get
		{
			if (project == null)
			{
				project = (IGatherProjectAdmin4)App.GatherProjects[ProjectName];
				if (project == null)
				{
					ULS.SendTraceTag(1684695602u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to find Project '{0}' (application '{1}')", ProjectName, applicationName);
					throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { ProjectName }));
				}
			}
			return project;
		}
	}

	internal string DefaultInstallationIndexLocation => RunOnServer(delegate
	{
		Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance value = server.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance>();
		if (value == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchDataAccessServiceInstanceDoesNotExist), new object[1] { server.Name }));
		}
		return value.DefaultInstallationIndexLocation;
	}, () => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.DefaultInstallationIndexLocation);

	internal string SystemDrive => RunOnServer(delegate
	{
		Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance value = server.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance>();
		if (value == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchDataAccessServiceInstanceDoesNotExist), new object[1] { server.Name }));
		}
		return value.SystemDrive;
	}, () => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SystemDrive);

	internal string IPAddress => RunOnServer(delegate
	{
		Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance value = server.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance>();
		if (value == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchDataAccessServiceInstanceDoesNotExist), new object[1] { server.Name }));
		}
		return value.IPAddress;
	}, () => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IPAddress);

	private Database SearchAdminDatabase => searchAdminDatabase;

	private string LogPrefix
	{
		get
		{
			if (string.IsNullOrEmpty(logPrefix))
			{
				logPrefix = "SearchApi (" + applicationName + "): ";
			}
			return logPrefix;
		}
	}

	private LogLevel NativeLoggingLevel
	{
		get
		{
			return nativeLoggingLevel;
		}
		set
		{
			nativeLoggingLevel = value;
		}
	}

	internal SearchApi()
	{
	}

	protected SearchApi(SPServer server)
	{
		if (server == null)
		{
			throw new ArgumentNullException("server");
		}
		this.server = server;
		mode = Mode.Server;
	}

	protected SearchApi(SPServer server, SearchServiceApplication application)
	{
		if (server == null)
		{
			throw new ArgumentNullException("server");
		}
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		this.server = server;
		searchServiceInstance = this.server.ServiceInstances.GetValue<SearchServiceInstance>();
		if (searchServiceInstance == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceDoesNotExist), new object[1] { this.server.Name }));
		}
		this.application = application;
		searchAdminDatabase = new Database(this, application.SearchAdminDatabaseConnectionString);
		applicationName = application.ApplicationName;
		mode = Mode.Regular;
	}

	internal SearchApi(string applicationName)
	{
		if (applicationName == null || applicationName.Trim().Length == 0)
		{
			throw new ArgumentNullException("applicationName");
		}
		server = SPServer.Local;
		if (server == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		searchServiceInstance = server.ServiceInstances.GetValue<SearchServiceInstance>();
		if (searchServiceInstance == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceDoesNotExist), new object[1] { server.Name }));
		}
		this.applicationName = applicationName;
		application = SearchContext.GetContext(this.applicationName).SearchApplication;
		if (application != null)
		{
			if (application.Status != SPObjectStatus.Online)
			{
				throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ApplicationNotReady), applicationName));
			}
			try
			{
				versionStamp = GetVersion();
			}
			catch (DeletedConcurrencyException)
			{
			}
			searchAdminDatabase = new Database(this, application.SearchAdminDatabaseConnectionString);
		}
		mode = Mode.Local;
	}

	protected SearchApi(SearchServiceApplication application)
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		searchServiceInstance = application.AdminComponent.Server;
		if (searchServiceInstance == null)
		{
			string text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoIndexerAssignedToApplication), new object[2]
			{
				application.AdminComponent.Name,
				application.DisplayName
			});
			ULS.SendTraceTag(1684695352u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchApi.cs throws exception:{0}", text);
			throw new InvalidOperationException(text);
		}
		this.application = application;
		applicationName = application.ApplicationName;
		server = searchServiceInstance.Server;
		if (this.application.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ApplicationNotReady), applicationName));
		}
		try
		{
			versionStamp = GetVersion();
		}
		catch (DeletedConcurrencyException)
		{
		}
		searchAdminDatabase = new Database(this, application.SearchAdminDatabaseConnectionString);
		mode = Mode.Admin;
	}

	protected SearchApi(string applicationName, string databaseConnectionString)
		: this(applicationName, databaseConnectionString, native: false)
	{
	}

	protected SearchApi(string applicationName, string databaseConnectionString, bool native)
	{
		LogTrivialCall("SearchApi", applicationName, databaseConnectionString);
		AssertParameter("applicationName", Microsoft.Office.Server.Search.DataVerification.IsValidSearchApplicationName(applicationName));
		AssertParameter("databaseConnectionString", Microsoft.Office.Server.Search.DataVerification.IsValidDatabaseConnectionString(databaseConnectionString));
		searchAdminDatabase = new Database(this, databaseConnectionString);
		this.applicationName = applicationName;
		if (native)
		{
			mode = Mode.Native;
			nativeLoggingLevel = LogLevel.Regular;
		}
		else
		{
			mode = Mode.Settings;
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(SPServer server)
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(server);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(SPServer server, SearchServiceApplication application)
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(server, application);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(SearchServiceApplication application)
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(application);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(string applicationName)
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(applicationName);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(string applicationName, string databaseConnectionString)
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(applicationName, databaseConnectionString);
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchApi CreateSearchApi(string applicationName, string databaseConnectionString, bool native)
	{
		return new Microsoft.Office.Server.Search.Administration.SearchApi(applicationName, databaseConnectionString, native);
	}

	internal int GetVersion()
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetVersion(), delegate
		{
			if (App.IsMounted)
			{
				return App.ConfigurationVersion;
			}
			throw new COMException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_GathererCorrupt_Error), new object[2] { server.Name, applicationName }), -2147024875);
		});
	}

	internal int GetRegistryVersion()
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetRegistryVersion(), () => App.CurrentRegistryVersion);
	}

	internal void IncreaseRegistryVersion()
	{
		RunVoidOnServer(delegate
		{
			SearchApplicationWebServiceProxy.IncreaseRegistryVersion();
		}, delegate
		{
			try
			{
				App.IncreaseRegistryVersion();
			}
			catch (Exception)
			{
			}
		});
	}

	internal int GetCrawlComponentRegistryVersion(string gathererApplicationName)
	{
		return ((IGatherApplication2)Apps[gathererApplicationName])?.CurrentRegistryVersion ?? (-1);
	}

	internal bool ReEncryptExistingPasswords(string oldMasterKey)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.ReEncryptExistingPasswords(oldMasterKey), delegate
		{
			try
			{
				App.ReEncryptExistingPasswords(oldMasterKey);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684695603u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ReEncryptExistingPasswords : reencryption with MasterKey {0} failed. Exception {1}", oldMasterKey, ex.ToString());
				return false;
			}
			return true;
		});
	}

	internal bool SetProperty(string propertyName, object value)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.SetProperty(propertyName, value), delegate
		{
			try
			{
				if (value is int)
				{
					App.SetProperty(propertyName, (int)value);
				}
				else
				{
					if (!(value is string varValue))
					{
						throw new ArgumentNullException("value");
					}
					App.SetProperty(propertyName, varValue);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1701996080u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SetProperty : failed propertyName {0}. Exception {1}", propertyName, ex.ToString());
				return false;
			}
			return true;
		});
	}

	internal object GetProperty(string propertyName)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetProperty(propertyName), delegate
		{
			try
			{
				return App.GetProperty(propertyName);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1701996081u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetProperty : failed propertyName {0} exception {1}", propertyName, ex.ToString());
				throw;
			}
		});
	}

	internal bool SetCrawlAccountMasterKey(string masterKey)
	{
		if (application.AdminComponent.Server != null && application.AdminComponent.Server.Server == SPServer.Local && !SetCrawlAccountMasterKey(masterKey, application.AdminComponent.Name))
		{
			return false;
		}
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)application.CrawlComponents)
		{
			if (item.Server != null && item.Server.Server == SPServer.Local)
			{
				SetCrawlAccountMasterKey(masterKey, item.Name);
			}
		}
		return true;
	}

	internal bool SetCrawlAccountMasterKey(string masterKey, string appName)
	{
		IGatherApplication2 gatherApplication = (IGatherApplication2)Apps[appName];
		if (gatherApplication == null)
		{
			return false;
		}
		try
		{
			gatherApplication.SetCrawlAccountEncryptionMasterKey(masterKey);
		}
		catch (Exception)
		{
			return false;
		}
		return true;
	}

	internal virtual int IncrementVersion(int versionIn)
	{
		if (application != null)
		{
			return versionIn;
		}
		return RunOnServer(() => SearchApplicationWebServiceProxy.IncrementVersion(versionIn), delegate
		{
			App.ValidateVersionForWrite(versionIn, out var plVersionOut);
			return plVersionOut;
		});
	}

	internal void ResetApp()
	{
		try
		{
			ULS.SendTraceTag(1684695604u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Resetting application '{0}'...", Application.DisplayName);
			if (!SetRequestResetSearchApplication(canWait: true))
			{
				ULS.SendTraceTag(1684695605u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Failed to post request to reset application");
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.UnableToResetSearchApplication), new object[1] { Application.DisplayName }));
			}
			MountApp();
			bool flag = false;
			while (!flag)
			{
				ULS.SendTraceTag(1684695606u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Sleep for 10 seconds for application reset to be completed");
				Thread.Sleep(10000);
				flag = IsSearchApplicationResetCompleted();
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (DeletedConcurrencyException ex3)
		{
			ULS.SendTraceTag(1684695609u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to Reset search application '{0}'; ignoring. {1}", Application.DisplayName, ex3.ToString());
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(1684695856u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to Reset search application '{0}'. {1}", Application.DisplayName, ex4.ToString());
			throw;
		}
	}

	internal void PostReset()
	{
		bool flag = false;
		DateTime dateTime = DateTime.UtcNow.AddHours(2.0);
		while (!flag)
		{
			flag = Application.ForceResume(Application.IsPaused());
			if (flag)
			{
				ULS.SendTraceTag(2228571u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Successfully resumed search application '{0}'.", Application.Name);
				continue;
			}
			if ((dateTime - DateTime.UtcNow).TotalMilliseconds < 0.0)
			{
				ULS.SendTraceTag(2228572u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "All the retries were failed to resume search application '{0}'.", Application.Name);
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.UnableToResumeSearchApplication), new object[1] { Application.DisplayName }));
			}
			ULS.SendTraceTag(2228573u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Failed to resume search application '{0}'. Sleep 15 seconds before retry.", Application.Name);
			Thread.Sleep(15000);
		}
		ULS.SendTraceTag(1684695607u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Successfully Reset search application '{0}'.", Application.DisplayName);
		if (Application.NeedsReset)
		{
			try
			{
				Application.NeedsReset = false;
				Application.Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				SearchServiceApplication searchServiceApplication = Application.Clone() as SearchServiceApplication;
				searchServiceApplication.NeedsReset = false;
				searchServiceApplication.Update();
			}
		}
		ULS.SendTraceTag(1684695608u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "NeedsReset is now set to 'false' on application '{0}'.", Application.DisplayName);
	}

	internal void ResetCeres()
	{
		Func<Exception> func = delegate
		{
			try
			{
				if (!SetIndexStatusChangeRequest(haveResetRequest: true, havePauseRequest: false, haveResumeRequest: false, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel.SAPL_PAUSE_MASTER_MERGE, 0))
				{
					throw new InvalidOperationException("Failed setting request to pause index");
				}
				while (!IsIndexResetCompleted())
				{
					Thread.Sleep(TimeSpan.FromSeconds(1.0));
				}
				return (Exception)null;
			}
			catch (Exception result)
			{
				return result;
			}
		};
		Func<IAnalysisEngineAgent, Exception> func2 = delegate(IAnalysisEngineAgent a)
		{
			((IContextChannel)a).OperationTimeout = TimeSpan.FromMinutes(5.0);
			try
			{
				a.ResetSsa();
				return (Exception)null;
			}
			catch (Exception result)
			{
				return result;
			}
		};
		int num = 10;
		bool flag = false;
		bool flag2 = false;
		while (num > 0 && (!flag2 || !flag))
		{
			ULS.SendTraceTag(926350u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Running ResetIndexSystem. Admin: '{0}'", application.SystemManagerLocations);
			Exception ex = null;
			try
			{
				SystemClient systemClient = application.GetSystemClient();
				try
				{
					IAsyncResult asyncResult = null;
					if (!flag)
					{
						asyncResult = func.BeginInvoke(null, null);
					}
					IAsyncResult asyncResult2 = null;
					if (!flag2)
					{
						IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
						asyncResult2 = func2.BeginInvoke(managementAgentClient, null, null);
					}
					if (asyncResult != null)
					{
						Exception ex2 = func.EndInvoke(asyncResult);
						flag = ex2 == null;
						if (ex2 != null)
						{
							ULS.SendTraceTag(926351u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Caught exception when resetting index controller for application '{0}': {1}", application.DisplayName, ex2);
							ex = ex2;
						}
					}
					if (asyncResult2 != null)
					{
						Exception ex3 = func2.EndInvoke(asyncResult2);
						flag2 = ex3 == null;
						if (ex3 != null)
						{
							ULS.SendTraceTag(926352u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Caught exception when resetting analysis engine for application '{0}': {1}", application.DisplayName, ex3);
							ex = ex3;
						}
					}
				}
				finally
				{
					try
					{
						systemClient.Disconnect();
					}
					catch (Exception)
					{
					}
				}
			}
			catch (Exception ex5)
			{
				ex = ex5;
			}
			bool flag3 = ex is InvalidOperationException { Message: not null } ex6 && ex6.Message.StartsWith("Failed to connect to system manager. SystemManagerLocations: ", StringComparison.Ordinal);
			if (ex is ControllerException || ex is SocketException || ex is RemotingException || ex is CommunicationException || flag3)
			{
				num--;
				ULS.SendTraceTag(926353u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "search application {0}: reset of index failed. {1}", application.DisplayName, (num > 0) ? "Retrying..." : "Giving up...");
				if (num <= 0)
				{
					throw ex;
				}
				Thread.Sleep(10000);
			}
			else if (ex != null)
			{
				ULS.SendTraceTag(926354u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "search application {0}: reset of index failed. {1}", application.DisplayName, ex);
				throw ex;
			}
		}
	}

	internal List<string> GetGathererApplications()
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetGathererApplications(), delegate
		{
			List<string> list = new List<string>();
			try
			{
				foreach (string key in new Microsoft.Office.Server.Search.Administration.Gatherer().GetApplications().Keys)
				{
					list.Add(key);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684695857u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to retrieve the list of gatherer applications; ignoring. {0}", ex.ToString());
			}
			return list;
		});
	}

	internal void InstallConnectionStrings()
	{
		InstallConnectionStrings(applicationName);
	}

	internal void InstallConnectionStrings(string gathererApplicationName)
	{
		RunVoidOnServer(delegate
		{
			SearchApplicationWebServiceProxy.InstallConnectionStrings(gathererApplicationName);
		}, delegate
		{
			ULS.SendTraceTag(1848711u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "InstallConnectionStrings for gatherer app '{0}'.", gathererApplicationName);
			application.CrawlStores.ForceRefresh();
			application.LinksStores.ForceRefresh();
			Microsoft.Search.Administration.Security.ApplicationRegistry.InstallConnectionStrings(application, gathererApplicationName);
		});
	}

	internal void MountApp(string gathererApplicationName)
	{
		RunVoidOnServer(delegate
		{
			SearchApplicationWebServiceProxy.MountApp(gathererApplicationName);
		}, delegate
		{
			ULS.SendTraceTag(1848712u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchApi.MountApp '{0}'.", gathererApplicationName);
			Apps.Mount(gathererApplicationName);
		});
	}

	internal void DismountApp(string gathererApplicationName)
	{
		RunVoidOnServer(delegate
		{
			SearchApplicationWebServiceProxy.DismountApp(gathererApplicationName);
		}, delegate
		{
			if (Apps[gathererApplicationName] != null)
			{
				Apps.Dismount(gathererApplicationName);
			}
		});
	}

	internal bool IsMounted()
	{
		return IsMounted(applicationName);
	}

	internal void MountApp()
	{
		MountApp(applicationName);
	}

	internal bool IsMounted(string gathererApplicationName)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.IsMounted(gathererApplicationName), () => Apps[gathererApplicationName] != null && ((IGatherApplication2)Apps[gathererApplicationName]).IsMounted);
	}

	internal void RemoveApp(string indexLocation)
	{
		RemoveApp(applicationName, indexLocation);
	}

	internal void RemoveApp(string gathererApplicationName, string indexLocation)
	{
		RemoveApp(gathererApplicationName, indexLocation, force: false);
	}

	internal void RemoveApp(string gathererApplicationName, string indexLocation, bool force)
	{
		ULS.SendTraceTag(1684695858u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Removing search gatherer application '{0}' from server '{1}' with index location '{2}'...", gathererApplicationName, server.Address, (indexLocation == null) ? string.Empty : indexLocation);
		try
		{
			RunVoidOnServer(delegate
			{
				SearchApplicationWebServiceProxy.RemoveApp(gathererApplicationName, indexLocation, force);
			}, delegate
			{
				Microsoft.Search.Administration.Security.ApplicationRegistry applicationRegistry = new Microsoft.Search.Administration.Security.ApplicationRegistry("Software\\Microsoft\\Office Server\\16.0\\Search", gathererApplicationName);
				if (IsAdminComponentName(gathererApplicationName))
				{
					ULS.SendTraceTag(1731294328u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "gatherer application {0} was determined to be an admin component", gathererApplicationName);
					applicationRegistry.DisableGathererApplicationLoad();
					if (Apps != null)
					{
						IGatherApplication2 gatherApplication = (IGatherApplication2)Apps[gathererApplicationName];
						if (gatherApplication != null && gatherApplication.IsMounted)
						{
							Apps.Dismount(gathererApplicationName);
						}
					}
					applicationRegistry.DeleteAllExceptConnectionStrings();
				}
				else
				{
					if (Apps != null)
					{
						IGatherApplication2 gatherApplication2 = (IGatherApplication2)Apps[gathererApplicationName];
						if (gatherApplication2 != null && gatherApplication2.IsMounted)
						{
							Apps.Remove(gathererApplicationName);
						}
						else
						{
							Apps.ForceRemove(gathererApplicationName);
						}
					}
					applicationRegistry.Unprovision();
				}
				new Microsoft.Search.Administration.Security.ComponentRegistry(gathererApplicationName).EnsureDoesNotExist();
				if (!string.IsNullOrEmpty(indexLocation))
				{
					DirectoryInfo directoryInfo = new DirectoryInfo(Path.Combine(indexLocation, gathererApplicationName));
					if (directoryInfo.Exists)
					{
						ULS.SendTraceTag(1684695859u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Deleting the old index location '{1}'...", gathererApplicationName, directoryInfo.FullName);
						directoryInfo.Delete(recursive: true);
					}
				}
			});
			ULS.SendTraceTag(1684695860u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Successfully removed the search gatherer application '{0}' from server '{1}'.", gathererApplicationName, server.Address);
		}
		catch (DeletedConcurrencyException ex)
		{
			ULS.SendTraceTag(1684695861u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to remove search gatherer application '{0}' from server '{1}' because it is already gone; ignoring. {2}", gathererApplicationName, server.Address, ex.ToString());
		}
		catch (IOException ex2)
		{
			ULS.SendTraceTag(1684695862u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to remove search gatherer application '{0}' from server '{1}' because it is being used by another process; ignoring. {2}", gathererApplicationName, server.Address, ex2.ToString());
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1684695863u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to remove the search gatherer application '{0}' from server '{1}'. {2}", gathererApplicationName, server.Address, ex3.ToString());
			throw;
		}
	}

	internal void DisableCrawlComponent(uint crawlComponentNumber)
	{
		ULS.SendTraceTag(1684695864u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Disabling search gatherer application '{0}' from server '{1}' ", applicationName, server.Address);
		try
		{
			RunVoidOnServer(delegate
			{
				SearchApplicationWebServiceProxy.DisableCrawlComponent(crawlComponentNumber);
			}, delegate
			{
				App.DisableCrawlComponent(crawlComponentNumber);
			});
			ULS.SendTraceTag(1684695865u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Successfully disabled the search gatherer application '{0}' from server '{1}'.", applicationName, server.Address);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684696112u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to disable the search gatherer application '{0}' from server '{1}'. {2}", applicationName, server.Address, ex.ToString());
			throw;
		}
	}

	internal bool AddApp(ComponentRole role, bool settingInRegistry, int id, string localStoragePath, bool master, Guid partitionGuid)
	{
		ULS.SendTraceTag(1684696113u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Adding search '{0}' gatherer application '{1}' to server '{2}'...", role.ToString(), applicationName, server.Address);
		return RunOnServer(() => SearchApplicationWebServiceProxy.AddApp(role, settingInRegistry, id, localStoragePath, master, partitionGuid), delegate
		{
			Microsoft.Office.Server.Search.Administration.GathererApplication gathererApplication = role switch
			{
				ComponentRole.Admin => new Microsoft.Office.Server.Search.Administration.OSSIndexGathererApplication(searchServiceInstance, application, localStoragePath, application.CloudIndex), 
				ComponentRole.Crawl => new Microsoft.Office.Server.Search.Administration.OSSCrawlGathererApplication(searchServiceInstance, application, id, localStoragePath, master), 
				_ => throw new ArgumentOutOfRangeException("role", role, string.Empty), 
			};
			gathererApplication.SettingsInRegistry = settingInRegistry;
			if (settingInRegistry)
			{
				IGatherApplication2 gatherApplication = (IGatherApplication2)Apps[gathererApplication.Name];
				if (gatherApplication != null && gatherApplication.IsMounted)
				{
					ULS.SendTraceTag(1684696114u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Gatherer application '{0}' already exists (and initialized) on server '{1}'.", gathererApplication.Name, server.Address);
					return false;
				}
			}
			Microsoft.Search.Administration.Security.ApplicationRegistry.InstallConnectionStrings(application, gathererApplication.Name);
			return gathererApplication.Provision();
		});
	}

	internal int RemoveAllGathererApplications()
	{
		ULS.SendTraceTag(1684696115u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Removing all gatherer applications from server '{0}'...", server.Address);
		return RunOnServer(delegate
		{
			if (application != null)
			{
				return SearchApplicationWebServiceProxy.RemoveAllGathererApplications();
			}
			foreach (SPServiceApplication searchApplication in SearchService.Local.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (!(searchServiceApplication == null))
				{
					ULS.SendTraceTag(1684696116u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Using application '{0}' to remote into server '{1}'.", searchServiceApplication.DisplayName, server.Address);
					return new Microsoft.Office.Server.Search.Administration.SearchApi(server, searchServiceApplication).RemoveAllGathererApplications();
				}
			}
			return 0;
		}, delegate
		{
			int num = 0;
			Exception ex = null;
			foreach (string gathererApplication in GetGathererApplications())
			{
				try
				{
					RemoveApp(gathererApplication, null);
				}
				catch (COMException ex2)
				{
					if (ex2.ErrorCode == -2147024891)
					{
						throw;
					}
					ex = ex2;
					continue;
				}
				catch (Exception ex3)
				{
					ex = ex3;
					continue;
				}
				num++;
			}
			if (ex != null)
			{
				throw ex;
			}
			return num;
		});
	}

	internal TriggerUpdate ValidateScheduleTrigger(byte[] trigger)
	{
		return ValidateScheduleTrigger(versionStamp, trigger);
	}

	internal virtual TriggerUpdate ValidateScheduleTrigger(int versionIn, byte[] trigger)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.ValidateScheduleTrigger(versionStamp, trigger), delegate
		{
			App.ValidateVersionForRead(versionIn);
			return Microsoft.Office.Server.Search.Administration.TaskScheduler.GetTriggerUpdate(trigger, application.Id.ToString());
		});
	}

	internal void SetDefaultGatheringAccount(string account, string password)
	{
		versionStamp = SetDefaultGatheringAccount(versionStamp, account, password);
	}

	internal int SetDefaultGatheringAccount(int versionIn, string account, string password)
	{
		if (!string.IsNullOrEmpty(account) && SearchService.Local.ProcessIdentity.CurrentIdentityType != IdentityType.SpecificUser && SPServer.LocalServerRole != SPServerRole.SingleServer)
		{
			throw new InvalidAccountException();
		}
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.SetDefaultGatheringAccount(versionIn, account, password), delegate
		{
			App.SetDefaultGatheringAccount(account, password);
		}, versionIn);
	}

	internal ContentStateInternal GetContentState()
	{
		return GetContentState(versionStamp);
	}

	internal virtual ContentStateInternal GetContentState(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetContentState(versionIn), delegate
		{
			ContentStateInternal contentStateInternal = new ContentStateInternal
			{
				retryLimit = App.RetryLimit,
				defaultGatheringAccount = App.DefaultGatheringAccountName
			};
			List<string> list = new List<string>();
			foreach (string item in (Array)Project.ClientCertificateNames)
			{
				list.Add(item);
			}
			contentStateInternal.clientCertificateNames = list.ToArray();
			string[] array2;
			if (!(Project.InProgressUrls is object[] array))
			{
				array2 = new string[0];
			}
			else
			{
				array2 = new string[array.Length];
				for (int i = 0; i < array.Length; i++)
				{
					array2[i] = (string)array[i];
				}
			}
			contentStateInternal.activeDocuments = array2;
			contentStateInternal.lotusNotesConfigured = false;
			SPServerCollection servers = SPFarm.Local.Servers;
			foreach (SPServer item2 in servers)
			{
				Microsoft.Office.Server.Search.Administration.NotesWebServiceInstance value = item2.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.NotesWebServiceInstance>();
				if (value != null && value.Status == SPObjectStatus.Online)
				{
					contentStateInternal.lotusNotesConfigured = true;
					break;
				}
			}
			if (contentStateInternal.lotusNotesConfigured)
			{
				NotesWebApplicationProxy lotusProxy = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetLotusProxy();
				if (null == lotusProxy)
				{
					ULS.SendTraceTag(1684696117u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Notes Web Service Application Proxy could not be found.");
				}
				SERVERITEM[] array3 = null;
				try
				{
					array3 = lotusProxy.EnumerateServers();
				}
				catch
				{
					ULS.SendTraceTag(1684696118u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "List of Notes servers could not be retrieved.");
					array3 = new SERVERITEM[0];
				}
				string[] array4 = new string[array3.Length];
				for (int j = 0; j < array3.Length; j++)
				{
					array4[j] = array3[j].serverId;
				}
				contentStateInternal.listKnownLotusNotesServers = array4;
			}
			return contentStateInternal;
		}, versionIn);
	}

	internal void SetRetryLimit(int retryLimit)
	{
		versionStamp = SetRetryLimit(versionStamp, retryLimit);
	}

	internal int SetRetryLimit(int versionIn, int retryLimit)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.SetRetryLimit(versionIn, retryLimit), delegate
		{
			App.RetryLimit = retryLimit;
		}, versionIn);
	}

	internal void SetContentSourcesMetadata(string metadata)
	{
		versionStamp = SetContentSourcesMetadata(versionStamp, metadata);
	}

	internal int SetContentSourcesMetadata(int versionIn, string metadata)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.SetContentSourcesMetadata(versionIn, metadata), delegate
		{
			Project.Gather.ContentSources.Metadata = metadata;
		}, versionIn);
	}

	internal CrawlMappingInternal[] GetCrawlMappings()
	{
		return GetCrawlMappings(versionStamp);
	}

	internal CrawlMappingInternal[] GetCrawlMappings(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetCrawlMappings(versionIn), delegate
		{
			List<CrawlMappingInternal> list = new List<CrawlMappingInternal>();
			foreach (IMapping mapping in Project.Gather.Mappings)
			{
				list.Add(new CrawlMappingInternal
				{
					source = mapping.From,
					target = mapping.To
				});
			}
			return list.ToArray();
		}, versionIn);
	}

	internal void AddCrawlMapping(string source, string target)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = AddCrawlMapping(versionStamp, currentUserForAudit, source, target);
	}

	internal int AddCrawlMapping(int versionIn, string currentUser, string source, string target)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.AddCrawlMapping(versionIn, currentUser, source, target), delegate
		{
			Project.Gather.Mappings.Add(source, target);
			ULS.SendMappedEventTag(1718051894u, ULSEvent.eventAdminAudit_ServerNameMappingAdded, source, target, currentUser);
		}, versionIn);
	}

	internal void RemoveCrawlMapping(string source)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = RemoveCrawlMapping(versionStamp, currentUserForAudit, source);
	}

	internal int RemoveCrawlMapping(int versionIn, string currentUser, string source)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.RemoveCrawlMapping(versionIn, currentUser, source), delegate
		{
			Project.Gather.Mappings.Remove(source);
			ULS.SendMappedEventTag(1718051895u, ULSEvent.eventAdminAudit_ServerNameMappingRemoved, source, currentUser);
		}, versionIn);
	}

	internal bool IsDeleteCrawlInProgress()
	{
		return IsDeleteCrawlInProgress(versionStamp);
	}

	internal bool IsDeleteCrawlInProgress(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.IsDeleteCrawlInProgress(versionIn), () => Project.Gather.Status == 10, versionIn);
	}

	internal Microsoft.Office.Server.Search.Internal.Administration.ContentSourcesInternal GetContentSources()
	{
		return GetContentSources(versionStamp);
	}

	internal virtual Microsoft.Office.Server.Search.Internal.Administration.ContentSourcesInternal GetContentSources(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetContentSources(versionIn), delegate
		{
			List<Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal> list = new List<Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal>();
			foreach (IContentSource contentSource in Project.Gather.ContentSources)
			{
				Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal contentSourceData = GetContentSourceData(contentSource, Project);
				list.Add(contentSourceData);
			}
			return new Microsoft.Office.Server.Search.Internal.Administration.ContentSourcesInternal
			{
				metadata = Project.Gather.ContentSources.Metadata,
				contentSourcesInternal = list.ToArray()
			};
		}, versionIn);
	}

	internal ContentSourceDynamicPropsInternal RefreshContentSource(int id)
	{
		return RefreshContentSource(versionStamp, id);
	}

	internal virtual ContentSourceDynamicPropsInternal RefreshContentSource(int versionIn, int id)
	{
		return ProtectedRefreshContentSource(versionIn, id);
	}

	protected ContentSourceDynamicPropsInternal ProtectedRefreshContentSource(int versionIn, int id)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.RefreshContentSource(versionIn, id), () => LocalRefreshContentSource(id), versionIn);
	}

	protected ContentSourceDynamicPropsInternal LocalRefreshContentSource(int id)
	{
		IContentSource iContentSourceById = GetIContentSourceById(id);
		if (iContentSourceById == null)
		{
			ULS.SendTraceTag(1684696119u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in RefreshContentSource().", id);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { id }));
		}
		ContentSourceDynamicPropsInternal contentSourceDynamicPropsInternal = new ContentSourceDynamicPropsInternal();
		contentSourceDynamicPropsInternal.crawlStatus = iContentSourceById.Status;
		contentSourceDynamicPropsInternal.crawlStarted = iContentSourceById.CrawlStarted;
		contentSourceDynamicPropsInternal.crawlCompleted = iContentSourceById.CrawlCompleted;
		contentSourceDynamicPropsInternal.deleteCount = iContentSourceById.CrawlDeletes;
		contentSourceDynamicPropsInternal.errorCount = iContentSourceById.CrawlErrors;
		contentSourceDynamicPropsInternal.levelHighErrorCount = iContentSourceById.CrawlLevelHighErrors;
		contentSourceDynamicPropsInternal.levelImportantRecurringErrorCount = iContentSourceById.CrawlLevelImportantRecurringErrors;
		contentSourceDynamicPropsInternal.levelHighRecurringErrorCount = iContentSourceById.CrawlLevelHighRecurringErrors;
		contentSourceDynamicPropsInternal.successCount = iContentSourceById.CrawlSuccesses;
		contentSourceDynamicPropsInternal.warningCount = iContentSourceById.CrawlWarnings;
		contentSourceDynamicPropsInternal.continuousCrawlStatus = iContentSourceById.ContinuousCrawlStatus;
		contentSourceDynamicPropsInternal.levelHighTotalCount = iContentSourceById.CrawlLevelHighTotalCount;
		contentSourceDynamicPropsInternal.levelImportantTotalCount = iContentSourceById.CrawlLevelImportantTotalCount;
		return contentSourceDynamicPropsInternal;
	}

	internal virtual int AddContentSource(int type, SharePointCrawlBehavior wssCrawlStyle, string name)
	{
		versionStamp = IncrementVersion(versionStamp);
		string currentUserForAudit = GetCurrentUserForAudit();
		return AddContentSource(versionStamp, currentUserForAudit, type, wssCrawlStyle, name);
	}

	internal virtual int AddContentSource(int versionIn, string currentUser, int type, SharePointCrawlBehavior wssCrawlStyle, string name)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.AddContentSource(versionIn, currentUser, type, wssCrawlStyle, name), delegate
		{
			IContentSource contentSource = Project.Gather.ContentSources.Add((uint)type, 1u, name, string.Empty, bFollowDirectories: false, bReadOnly: false, -1, (uint)wssCrawlStyle);
			ULSEvent.eventAdminAudit_ContentSourceAdded.Send(contentSource.ContentSourceName, currentUser);
			return (int)contentSource.ContentSourceID;
		});
	}

	internal void EditContentSource(int id, string name, string metadata, int hostDepth, int enumerationDepth, bool followDirectories, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] startAddresses, byte[] fullCrawlTrigger, byte[] incCrawlTrigger, int crawlPriority)
	{
		EditContentSource(id, name, metadata, hostDepth, enumerationDepth, followDirectories, startAddresses, fullCrawlTrigger, incCrawlTrigger, crawlPriority, 0, enableContinuousCrawls: false);
	}

	internal void EditContentSource(int id, string name, string metadata, int hostDepth, int enumerationDepth, bool followDirectories, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] startAddresses, byte[] fullCrawlTrigger, byte[] incCrawlTrigger, int crawlPriority, int refreshCrawls, bool enableContinuousCrawls)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = EditContentSource(versionStamp, currentUserForAudit, id, name, metadata, hostDepth, enumerationDepth, followDirectories, startAddresses, fullCrawlTrigger, incCrawlTrigger, crawlPriority, refreshCrawls, enableContinuousCrawls);
	}

	internal virtual IContentSource GetIContentSourceById(int id)
	{
		return Project.Gather.ContentSources[id];
	}

	protected void LocalEditContentSource(string currentUser, int id, string name, string metadata, int hostDepth, int enumerationDepth, bool followDirectories, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] startAddresses, byte[] fullCrawlTrigger, byte[] incCrawlTrigger, int crawlPriority, int refreshCrawls, bool enableContinuousCrawls)
	{
		IContentSource iContentSourceById = GetIContentSourceById(id);
		if (iContentSourceById == null)
		{
			ULS.SendTraceTag(1684696121u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in EditContentSource().", id);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { id }));
		}
		bool flag = false;
		if (string.Compare(iContentSourceById.ContentSourceName, name, StringComparison.InvariantCulture) != 0)
		{
			iContentSourceById.ContentSourceName = name;
			flag = true;
		}
		if (string.Compare(iContentSourceById.Metadata, metadata, StringComparison.InvariantCultureIgnoreCase) != 0)
		{
			iContentSourceById.Metadata = metadata;
			flag = true;
		}
		int num = ((hostDepth == int.MaxValue) ? (-1) : hostDepth);
		if (iContentSourceById.HostDepth != num)
		{
			iContentSourceById.HostDepth = num;
			flag = true;
		}
		bool flag2 = false;
		byte[] array = iContentSourceById.FullCrawlTrigger as byte[];
		if (array != fullCrawlTrigger)
		{
			if (array == null || fullCrawlTrigger == null || array.Length != fullCrawlTrigger.Length)
			{
				iContentSourceById.FullCrawlTrigger = fullCrawlTrigger;
				flag2 = true;
			}
			else
			{
				for (int i = 0; i < fullCrawlTrigger.Length; i++)
				{
					if (array[i] != fullCrawlTrigger[i])
					{
						iContentSourceById.FullCrawlTrigger = fullCrawlTrigger;
						flag2 = true;
						break;
					}
				}
			}
		}
		array = iContentSourceById.IncCrawlTrigger as byte[];
		if (array != incCrawlTrigger)
		{
			if (array == null || incCrawlTrigger == null || array.Length != incCrawlTrigger.Length)
			{
				iContentSourceById.IncCrawlTrigger = incCrawlTrigger;
				flag2 = true;
			}
			else
			{
				for (int j = 0; j < incCrawlTrigger.Length; j++)
				{
					if (array[j] != incCrawlTrigger[j])
					{
						iContentSourceById.IncCrawlTrigger = incCrawlTrigger;
						flag2 = true;
						break;
					}
				}
			}
		}
		if (flag2)
		{
			ULSEvent.eventAdminAudit_ScheduleModified.Send(iContentSourceById.ContentSourceName, currentUser);
		}
		Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] startAddressesData = GetStartAddressesData(iContentSourceById);
		Dictionary<Uri, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal> dictionary = new Dictionary<Uri, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal>();
		Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] array2 = startAddressesData;
		foreach (Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal startAddressInternal in array2)
		{
			dictionary.Add(new Uri(startAddressInternal.uri), startAddressInternal);
		}
		Dictionary<Uri, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal> dictionary2 = new Dictionary<Uri, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal>();
		foreach (Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal startAddressInternal2 in startAddresses)
		{
			dictionary2.Add(new Uri(startAddressInternal2.uri), startAddressInternal2);
		}
		List<string> list = new List<string>();
		foreach (KeyValuePair<Uri, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal> item in dictionary)
		{
			if (!dictionary2.ContainsKey(item.Key))
			{
				if (iContentSourceById.WssCrawlStyle == 1)
				{
					CleanSiteAndPathRule(item.Key);
				}
				ULS.SendTraceTag(1684696369u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': EditContentSource is removing start address '{1}'.", applicationName, item.Value.uri);
				list.Add(item.Value.uri);
			}
		}
		if (list.Count > 0)
		{
			iContentSourceById.StartAddresses.RemoveEx(list.ToArray());
			ULSEvent.eventAdminAudit_StartAddressRemoved.Send(iContentSourceById.ContentSourceName, GetCurrentUserForAudit());
		}
		Uri uri = null;
		try
		{
			bool flag3 = false;
			foreach (KeyValuePair<Uri, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal> item2 in dictionary2)
			{
				if (!dictionary.ContainsKey(item2.Key))
				{
					uri = item2.Key;
					string text = uri.ToString().TrimEnd('/');
					if (iContentSourceById.WssCrawlStyle == 1)
					{
						AddSiteAndPathRule(uri);
					}
					else
					{
						string authority = uri.Authority;
						ISiteRestriction iSiteRestriction = GetISiteRestriction(authority);
						if (iSiteRestriction != null)
						{
							string bstrName = uri.Scheme + Uri.SchemeDelimiter + uri.Authority + "/*";
							if (iSiteRestriction.Paths[bstrName] != null)
							{
								ULS.SendTraceTag(1684696371u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': Cannot add address '{1}'. An address already exists for this host which is crawling by site collection.", applicationName, text);
								throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectAlreadyExistsExceptionMessage), new object[1] { item2.Key.ToString() }), item2.Key.ToString());
							}
						}
					}
					ULS.SendTraceTag(1684696372u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': EditContentSource is adding start address '{1}'.", applicationName, text);
					IStartAddress startAddress = iContentSourceById.StartAddresses.Add(1u, text);
					SetPartitionNameOfStartAddress(startAddress);
					startAddress.SetCrawlTarget(item2.Value.crawlTarget, item2.Value.useSSLWithCT ? 1 : 0, item2.Value.useCTForIntranet ? 1 : 0);
					flag3 = true;
				}
				else
				{
					Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal value = item2.Value;
					Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal startAddressInternal3 = dictionary[item2.Key];
					if (value.crawlTarget != startAddressInternal3.crawlTarget || value.useSSLWithCT != startAddressInternal3.useSSLWithCT || value.useCTForIntranet != startAddressInternal3.useCTForIntranet)
					{
						IStartAddress startAddress2 = iContentSourceById.StartAddresses[startAddressInternal3.uri];
						startAddress2.SetCrawlTarget(value.crawlTarget, value.useSSLWithCT ? 1 : 0, value.useCTForIntranet ? 1 : 0);
						flag3 = true;
					}
				}
			}
			if (flag3)
			{
				ULSEvent.eventAdminAudit_StartAddressAdded.Send(iContentSourceById.ContentSourceName, currentUser);
			}
		}
		catch (Exception ex)
		{
			ex.Data.Add("error", uri);
			throw;
		}
		int num2 = ((enumerationDepth == int.MaxValue) ? (-1) : enumerationDepth);
		if (iContentSourceById.EnumerationDepth != num2)
		{
			iContentSourceById.EnumerationDepth = num2;
			flag = true;
		}
		if (iContentSourceById.FollowDirectories != followDirectories)
		{
			iContentSourceById.FollowDirectories = followDirectories;
			flag = true;
		}
		if (iContentSourceById.CrawlPriority != crawlPriority)
		{
			iContentSourceById.CrawlPriority = crawlPriority;
			flag = true;
		}
		if (iContentSourceById.RefreshCrawls != refreshCrawls)
		{
			iContentSourceById.RefreshCrawls = refreshCrawls;
			flag = true;
		}
		if (iContentSourceById.EnableContinuousCrawls != enableContinuousCrawls)
		{
			iContentSourceById.EnableContinuousCrawls = enableContinuousCrawls;
			flag = true;
		}
		if (flag)
		{
			ULSEvent.eventAdminAudit_ContentSourceSettingsModified.Send(iContentSourceById.ContentSourceName, currentUser);
		}
	}

	internal virtual ISiteRestriction GetISiteRestriction(string hostAddr)
	{
		return Project.Gather.Sites[hostAddr];
	}

	internal virtual int EditContentSource(int versionIn, string currentUser, int id, string name, string metadata, int hostDepth, int enumerationDepth, bool followDirectories, Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] startAddresses, byte[] fullCrawlTrigger, byte[] incCrawlTrigger, int crawlPriority, int refreshCrawls, bool coninousCrawls)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.EditContentSource(versionIn, currentUser, id, name, metadata, hostDepth, enumerationDepth, followDirectories, startAddresses, fullCrawlTrigger, incCrawlTrigger, crawlPriority, refreshCrawls, coninousCrawls), delegate
		{
			LocalEditContentSource(currentUser, id, name, metadata, hostDepth, enumerationDepth, followDirectories, startAddresses, fullCrawlTrigger, incCrawlTrigger, crawlPriority, refreshCrawls, coninousCrawls);
		}, versionIn);
	}

	internal void RemoveContentSource(int id)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = RemoveContentSource(versionStamp, currentUserForAudit, id);
	}

	internal virtual int RemoveContentSource(int versionIn, string currentUser, int id)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.RemoveContentSource(versionIn, currentUser, id), delegate
		{
			IContentSource contentSource = Project.Gather.ContentSources[id];
			if (contentSource == null)
			{
				ULS.SendTraceTag(1684696375u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in RemoveContentSource().", id);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { id }));
			}
			if (contentSource.WssCrawlStyle == 1)
			{
				foreach (IStartAddress startAddress in contentSource.StartAddresses)
				{
					CleanSiteAndPathRule(new Uri(startAddress.URL));
				}
			}
			Project.Gather.ContentSources.Remove(id);
			ULSEvent.eventAdminAudit_ContentSourceRemoved.Send(contentSource.ContentSourceName, currentUser);
		}, versionIn);
	}

	internal virtual ContentSourceDynamicPropsInternal StartCrawl(int contentSource, int type)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		return StartCrawl(versionStamp, currentUserForAudit, contentSource, type);
	}

	internal ContentSourceDynamicPropsInternal StartCrawl(int versionIn, string currentUser, int contentSource, int type)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.StartCrawl(versionIn, currentUser, contentSource, type), delegate
		{
			IContentSource contentSource2 = Project.Gather.ContentSources[contentSource];
			if (contentSource2 == null)
			{
				ULS.SendTraceTag(1684696377u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in StartCrawl().", contentSource);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { contentSource }));
			}
			contentSource2.StartCrawl(type);
			if (type == 0)
			{
				ULSEvent.eventAdminAudit_FullCrawlStarted.Send(contentSource2.ContentSourceName, currentUser);
			}
			else if (type == 1)
			{
				ULSEvent.eventAdminAudit_IncCrawlStarted.Send(contentSource2.ContentSourceName, currentUser);
			}
			return RefreshContentSource(versionIn, contentSource);
		}, versionIn);
	}

	internal ContentSourceDynamicPropsInternal PauseCrawl(int contentSource)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		return PauseCrawl(versionStamp, currentUserForAudit, contentSource);
	}

	internal ContentSourceDynamicPropsInternal PauseCrawl(int versionIn, string currentUser, int contentSource)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.PauseCrawl(versionIn, currentUser, contentSource), delegate
		{
			IContentSource contentSource2 = Project.Gather.ContentSources[contentSource];
			if (contentSource2 == null)
			{
				ULS.SendTraceTag(1684696626u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in PauseCrawl().", contentSource);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { contentSource }));
			}
			contentSource2.PauseCrawl();
			ULSEvent.eventAdminAudit_CrawlPaused.Send(contentSource2.ContentSourceName, currentUser);
			return RefreshContentSource(versionIn, contentSource);
		}, versionIn);
	}

	internal ContentSourceDynamicPropsInternal ResumeCrawl(int contentSource)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		return ResumeCrawl(versionStamp, currentUserForAudit, contentSource);
	}

	internal ContentSourceDynamicPropsInternal ResumeCrawl(int versionIn, string currentUser, int contentSource)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.ResumeCrawl(versionIn, currentUser, contentSource), delegate
		{
			IContentSource contentSource2 = Project.Gather.ContentSources[contentSource];
			if (contentSource2 == null)
			{
				ULS.SendTraceTag(1684696628u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in ResumeCrawl().", contentSource);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { contentSource }));
			}
			contentSource2.ResumeCrawl();
			ULSEvent.eventAdminAudit_CrawlResumed.Send(contentSource2.ContentSourceName, currentUser);
			return RefreshContentSource(versionIn, contentSource);
		}, versionIn);
	}

	internal ContentSourceDynamicPropsInternal SetProperty(int contentSource, string propertyName, object value)
	{
		return SetProperty(versionStamp, contentSource, propertyName, value);
	}

	internal ContentSourceDynamicPropsInternal SetProperty(int versionIn, int contentSource, string propertyName, object value)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.SetContentSourceProperty(versionIn, contentSource, propertyName, value), delegate
		{
			IContentSource contentSource2 = Project.Gather.ContentSources[contentSource];
			if (contentSource2 == null)
			{
				ULS.SendTraceTag(1701996082u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in SetProperty().", contentSource);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { contentSource }));
			}
			if (value is int)
			{
				contentSource2.SetProperty(propertyName, (int)value);
			}
			else
			{
				if (!(value is string varValue))
				{
					throw new ArgumentNullException("value");
				}
				contentSource2.SetProperty(propertyName, varValue);
			}
			return RefreshContentSource(versionIn, contentSource);
		}, versionIn);
	}

	internal object GetProperty(int contentSource, string propertyName)
	{
		return GetProperty(versionStamp, contentSource, propertyName);
	}

	internal object GetProperty(int versionIn, int contentSource, string propertyName)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetContentSourceProperty(versionIn, contentSource, propertyName), delegate
		{
			IContentSource contentSource2 = Project.Gather.ContentSources[contentSource];
			if (contentSource2 == null)
			{
				ULS.SendTraceTag(1701996083u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in GetProperty().", contentSource);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { contentSource }));
			}
			return contentSource2.GetProperty(propertyName);
		}, versionIn);
	}

	internal ContentSourceDynamicPropsInternal StopCrawl(int contentSource)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		return StopCrawl(versionStamp, currentUserForAudit, contentSource);
	}

	internal ContentSourceDynamicPropsInternal StopCrawl(int versionIn, string currentUser, int contentSource)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.StopCrawl(versionIn, currentUser, contentSource), delegate
		{
			IContentSource contentSource2 = Project.Gather.ContentSources[contentSource];
			if (contentSource2 == null)
			{
				ULS.SendTraceTag(1684696630u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to acquire IContentSource {0} interface in StopCrawl().", contentSource);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { contentSource }));
			}
			contentSource2.StopCrawl();
			ULSEvent.eventAdminAudit_CrawlStopped.Send(contentSource2.ContentSourceName, currentUser);
			return RefreshContentSource(versionIn, contentSource);
		}, versionIn);
	}

	internal void AddExtension(string ext)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = AddExtension(versionStamp, currentUserForAudit, ext);
	}

	internal int AddExtension(int versionIn, string currentUser, string ext)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.AddExtension(versionIn, currentUser, ext), delegate
		{
			Project.Gather.Extensions.Add(ext);
			ULS.SendMappedEventTag(1718051896u, ULSEvent.eventAdminAudit_FileTypeAdded, ext, currentUser);
		}, versionIn);
	}

	internal void RemoveExtension(string ext)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = RemoveExtension(versionStamp, currentUserForAudit, ext);
	}

	internal int RemoveExtension(int versionIn, string currentUser, string ext)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.RemoveExtension(versionIn, currentUser, ext), delegate
		{
			Project.Gather.Extensions.Remove(ext);
			ULS.SendMappedEventTag(1718051897u, ULSEvent.eventAdminAudit_FileTypeRemoved, ext, currentUser);
		}, versionIn);
	}

	public void SetPartitionNameOfStartAddress(IStartAddress sa)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		string uRL = sa.URL;
		int num = uRL.IndexOf("/contentdbid=");
		if (num != -1)
		{
			num += "/contentdbid=".Length;
			string input = uRL.Substring(num);
			if (!Guid.TryParse(input, out var result))
			{
				ULS.SendTraceTag(1606920u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Could not set the Partition Name. Invalid GUID present in the URL {0}. Expected Guid of format {00000000-0000-0000-0000-000000000000}", uRL);
				throw new FormatException();
			}
			sa.PartitionName = result.ToString("B");
		}
	}

	public void ClearExtensionList()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(application, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = ClearExtensionList(versionStamp, currentUserForAudit);
	}

	internal int ClearExtensionList(int versionIn, string currentUser)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.ClearExtensionList(versionIn, currentUser), delegate
		{
			IGatherAdmin gather = Project.Gather;
			List<string> list = new List<string>();
			foreach (IExtension extension in gather.Extensions)
			{
				list.Add(extension.Extension);
			}
			foreach (string item in list)
			{
				gather.Extensions.Remove(item);
			}
			ULS.SendMappedEventTag(1718052144u, ULSEvent.eventAdminAudit_FileTypeAllRemoved, currentUser);
		}, versionIn);
	}

	internal string[] GetExtensionList()
	{
		return GetExtensionList(versionStamp);
	}

	internal string[] GetExtensionList(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetExtensionList(versionIn), delegate
		{
			IGatherAdmin gather = Project.Gather;
			List<string> list = new List<string>();
			foreach (IExtension extension in gather.Extensions)
			{
				list.Add(extension.Extension);
			}
			return list.ToArray();
		}, versionIn);
	}

	internal void SetIsExtensionIncludeList(bool isInclude)
	{
		versionStamp = SetIsExtensionIncludeList(versionStamp, isInclude);
	}

	internal int SetIsExtensionIncludeList(int versionIn, bool isInclude)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.SetIsExtensionIncludeList(versionIn, isInclude), delegate
		{
			Project.Gather.Extensions.IncludedExtensions = isInclude;
		}, versionIn);
	}

	internal bool IsExtensionIncludeList()
	{
		return IsExtensionIncludeList(versionStamp);
	}

	internal bool IsExtensionIncludeList(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.IsExtensionIncludeList(versionIn), () => Project.Gather.Extensions.IncludedExtensions, versionIn);
	}

	internal string AddCrawlRule(bool isIncludeRule, bool isAdvancedRegularExpression, string path)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = IncrementVersion(versionStamp);
		return AddCrawlRule(versionStamp, currentUserForAudit, isIncludeRule, isAdvancedRegularExpression, path);
	}

	internal string AddCrawlRule(bool isIncludeRule, string path)
	{
		return AddCrawlRule(isIncludeRule, isAdvancedRegularExpression: false, path);
	}

	internal virtual string AddCrawlRule(int versionIn, string currentUser, bool isIncludeRule, bool isAdvancedRegularExpression, string path)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.AddAdvancedCrawlRule(versionIn, currentUser, isIncludeRule, isAdvancedRegularExpression, path), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				siteRestriction = gather.Sites.Add("*", fIncluded: true);
			}
			ISitePaths paths = siteRestriction.Paths;
			paths.CheckRegExp(path, isAdvancedRegularExpression);
			ISitePath sitePath = paths.AddRegExp(path, isIncludeRule, isAdvancedRegularExpression);
			ULSEvent.eventAdminAudit_RuleAdded.Send(sitePath.Path, currentUser);
			return sitePath.Path;
		});
	}

	internal string AddCrawlRule(int versionIn, string currentUser, bool isIncludeRule, string path)
	{
		return AddCrawlRule(versionIn, currentUser, isIncludeRule, isAdvancedRegularExpression: false, path);
	}

	internal void RemoveCrawlRule(string path)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = RemoveCrawlRule(versionStamp, currentUserForAudit, path);
	}

	internal virtual int RemoveCrawlRule(int versionIn, string currentUser, string path)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.RemoveCrawlRule(versionIn, currentUser, path), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684696880u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The '*' site rule does not exist.");
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { "*" }));
			}
			ISitePaths paths = siteRestriction.Paths;
			ISitePath2 sitePath = (ISitePath2)paths[path];
			paths.Remove(path);
			ULSEvent.eventAdminAudit_RuleRemoved.Send(sitePath.Path, currentUser);
		}, versionIn);
	}

	internal CrawlRuleInternal[] GetCrawlRuleList()
	{
		return GetCrawlRuleList(versionStamp);
	}

	internal virtual CrawlRuleInternal[] GetCrawlRuleList(int versionIn)
	{
		if (Version == -1)
		{
			return new CrawlRuleInternal[0];
		}
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetCrawlRuleList(versionIn), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684696882u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Trying to enumerate the '*' site rule but it does not exist.");
				return new CrawlRuleInternal[0];
			}
			ISitePaths paths = siteRestriction.Paths;
			List<CrawlRuleInternal> list = new List<CrawlRuleInternal>();
			foreach (ISitePath2 item in paths)
			{
				list.Add(new CrawlRuleInternal
				{
					path = item.Path,
					type = ((!item.Included) ? 1 : 0),
					authenticationType = item.AuthenticationType,
					accountName = item.AccountName,
					contentClass = item.ContentClass,
					suppressIndexing = item.SuppressIndex,
					followComplexUrls = item.FollowComplexUrls,
					crawlAsHttp = item.CrawlAsHttp,
					isAdvancedRegularExpression = item.IsAdvancedRegularExpression,
					pluggableSecurityTrimmerId = item.PluggableSecurityTrimmerId,
					authUrl = item.FormsAuthURL,
					authData = item.FormsAuthPost,
					miscData = item.SearchPropertyMappingUrl,
					accountLastModified = item.AccountLastModified
				});
			}
			return list.ToArray();
		}, versionIn);
	}

	internal void ActivateCrawlRule(string path)
	{
		versionStamp = ActivateCrawlRule(versionStamp, path);
	}

	internal int ActivateCrawlRule(int versionIn, string path)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.ActivateCrawlRule(versionIn, path), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684696883u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The '*' site rule does not exist.");
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { "*" }));
			}
			ISitePaths paths = siteRestriction.Paths;
			ISitePath2 sitePath = (ISitePath2)paths[path];
			if (sitePath == null)
			{
				ULS.SendTraceTag(1684696884u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The path {0} does not exist.", path);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { path }));
			}
		}, versionIn);
	}

	internal string UpdateCrawlRule(string path, CrawlRuleInternal rule)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = IncrementVersion(versionStamp);
		return UpdateCrawlRule(versionStamp, currentUserForAudit, path, rule);
	}

	internal virtual string UpdateCrawlRule(int versionIn, string currentUser, string path, CrawlRuleInternal rule)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.UpdateCrawlRule(versionIn, currentUser, path, rule), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684696885u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The '*' site rule does not exist.");
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { "*" }));
			}
			ISitePaths paths = siteRestriction.Paths;
			ISitePath2 sitePath = (ISitePath2)paths[path];
			LocalUpdateCrawlRule(currentUser, sitePath, path, rule);
			return sitePath.Path2;
		});
	}

	protected static void LocalUpdateCrawlRule(string currentUser, ISitePath2 pathRule, string path, CrawlRuleInternal rule)
	{
		if (pathRule == null)
		{
			ULS.SendTraceTag(1684696886u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The path {0} does not exist.", path);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { path }));
		}
		bool flag = false;
		if (string.Compare(pathRule.Path2, rule.path, StringComparison.InvariantCulture) != 0)
		{
			pathRule.SetPathEx(rule.path, rule.isAdvancedRegularExpression);
			flag = true;
		}
		else if (pathRule.IsAdvancedRegularExpression != rule.isAdvancedRegularExpression)
		{
			pathRule.IsAdvancedRegularExpression = rule.isAdvancedRegularExpression;
			flag = true;
		}
		bool flag2 = rule.type == 0;
		if (pathRule.Included != flag2)
		{
			pathRule.Included = flag2;
			flag = true;
		}
		if (pathRule.SuppressIndex != rule.suppressIndexing)
		{
			pathRule.SuppressIndex = rule.suppressIndexing;
			flag = true;
		}
		if (pathRule.FollowComplexUrls != rule.followComplexUrls)
		{
			pathRule.FollowComplexUrls = rule.followComplexUrls;
			flag = true;
		}
		if (pathRule.CrawlAsHttp != rule.crawlAsHttp)
		{
			pathRule.CrawlAsHttp = rule.crawlAsHttp;
			flag = true;
		}
		if (flag)
		{
			ULSEvent.eventAdminAudit_RuleModified.Send(pathRule.Path, currentUser);
		}
		if (string.Compare(pathRule.ContentClass, rule.contentClass, StringComparison.InvariantCultureIgnoreCase) != 0)
		{
			pathRule.ContentClass = rule.contentClass;
			flag = true;
		}
		if (pathRule.PluggableSecurityTrimmerId != rule.pluggableSecurityTrimmerId)
		{
			pathRule.PluggableSecurityTrimmerId = rule.pluggableSecurityTrimmerId;
			flag = true;
		}
		if (string.Compare(pathRule.SearchPropertyMappingUrl, rule.miscData, StringComparison.InvariantCultureIgnoreCase) != 0)
		{
			pathRule.SearchPropertyMappingUrl = rule.miscData;
			flag = true;
		}
		if (flag)
		{
			ULSEvent.eventAdminAudit_RuleModified.Send(pathRule.Path, GetCurrentUserForAudit());
		}
	}

	internal bool TestCrawlRule(string path, string url)
	{
		return TestCrawlRule(versionStamp, path, url);
	}

	internal bool TestCrawlRule(int versionIn, string path, string url)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.TestCrawlRule(versionIn, path, url), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684696889u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The '*' site rule does not exist.");
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { "*" }));
			}
			ISitePaths paths = siteRestriction.Paths;
			ISitePath2 sitePath = (ISitePath2)paths[path];
			if (sitePath == null)
			{
				ULS.SendTraceTag(1684697136u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The path {0} does not exist.", path);
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { path }));
			}
			return sitePath.Match(url);
		}, versionIn);
	}

	internal string TestCrawlRules(string url)
	{
		return TestCrawlRules(versionStamp, url);
	}

	internal virtual string TestCrawlRules(int versionIn, string url)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.TestCrawlRules(versionIn, url), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684697137u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The '*' site rule does not exist so the test cannot be performed.");
				return (string)null;
			}
			ISitePaths paths = siteRestriction.Paths;
			return paths.Match(url);
		}, versionIn);
	}

	internal void SetCrawlRulePriority(string path, int currentPriority, int newPriority)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		versionStamp = SetCrawlRulePriority(versionStamp, currentUserForAudit, path, currentPriority, newPriority);
	}

	internal int SetCrawlRulePriority(int versionIn, string currentUser, string path, int currentPriority, int newPriority)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.SetCrawlRulePriority(versionIn, currentUser, path, currentPriority, newPriority), delegate
		{
			if (currentPriority != newPriority)
			{
				IGatherAdmin gather = Project.Gather;
				ISiteRestriction siteRestriction = gather.Sites["*"];
				if (siteRestriction == null)
				{
					ULS.SendTraceTag(1684697138u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The '*' site rule does not exist.");
					throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { "*" }));
				}
				ISitePaths paths = siteRestriction.Paths;
				paths.MoveOrder(path, currentPriority - newPriority);
				ULSEvent.eventAdminAudit_RuleOrderChanged.Send(path, currentPriority + 1, newPriority + 1, currentUser);
			}
		}, versionIn);
	}

	internal void SetCrawlRuleCredentials(string path, int authType, string authString1, string authString2)
	{
		versionStamp = SetCrawlRuleCredentials2(versionStamp, path, authType, authString1, authString2, string.Empty, string.Empty, DateTime.MinValue);
	}

	internal void SetCrawlRuleCredentials2(string path, int authType, string authString1, string authString2, string authString3, string authString4, DateTime lastModified)
	{
		versionStamp = SetCrawlRuleCredentials2(versionStamp, path, authType, authString1, authString2, authString3, authString4, lastModified);
	}

	internal int SetCrawlRuleCredentials(int versionIn, string path, int authType, string authString1, string authString2)
	{
		return SetCrawlRuleCredentials2(versionIn, path, authType, authString1, authString2, string.Empty, string.Empty, DateTime.MinValue);
	}

	internal virtual int SetCrawlRuleCredentials2(int versionIn, string path, int authType, string authString1, string authString2, string authString3, string authString4, DateTime lastModified)
	{
		string currentUserForAudit = GetCurrentUserForAudit();
		return SetCrawlRuleCredentials2(versionIn, currentUserForAudit, path, authType, authString1, authString2, authString3, authString4, lastModified);
	}

	internal virtual int SetCrawlRuleCredentials2(int versionIn, string currentUser, string path, int authType, string authString1, string authString2, string authString3, string authString4, DateTime lastModified)
	{
		if (!Enum.IsDefined(typeof(CrawlRuleAuthenticationType), authType))
		{
			throw new InvalidEnumArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlRuleAuthenticationType));
		}
		CrawlRuleAuthenticationType crawlRuleAuthenticationType = (CrawlRuleAuthenticationType)authType;
		if (!string.IsNullOrEmpty(authString1) && crawlRuleAuthenticationType != CrawlRuleAuthenticationType.DefaultRuleAccess && SearchService.Local.ProcessIdentity.CurrentIdentityType != IdentityType.SpecificUser && SPServer.LocalServerRole != SPServerRole.SingleServer)
		{
			throw new InvalidAccountException();
		}
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.SetCrawlRuleCredentials2(versionIn, currentUser, path, authType, authString1, authString2, authString3, authString4, lastModified), delegate
		{
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites["*"];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684697140u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The '*' site rule does not exist.");
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { "*" }));
			}
			ISitePaths paths = siteRestriction.Paths;
			ISitePath2 pathRule = (ISitePath2)paths[path];
			LocalSetCrawlRuleCredential(currentUser, pathRule, path, authType, authString1, authString2, authString3, authString4, lastModified);
		}, versionIn);
	}

	protected static void LocalSetCrawlRuleCredential(string currentUser, ISitePath2 pathRule, string path, int authType, string authString1, string authString2, string authString3, string authString4, DateTime lastModified)
	{
		if (pathRule == null)
		{
			ULS.SendTraceTag(1684697141u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The path {0} does not exist.", path);
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundExceptionMessage), new object[1] { path }));
		}
		switch (authType)
		{
		case 0:
			pathRule.SetAccount(string.Empty, string.Empty, authType);
			break;
		case 1:
		case 2:
			pathRule.SetAccount(authString1, authString2, authType);
			break;
		case 3:
			pathRule.SetAccount(authString1, string.Empty, authType);
			break;
		case 4:
			pathRule.SetAccount(string.Empty, authString3, authType);
			pathRule.FormsAuthURL = authString1;
			pathRule.FormsAuthPost = authString2;
			pathRule.SearchPropertyMappingUrl = authString4;
			break;
		case 5:
			pathRule.SetAccount(string.Empty, authString1, authType);
			pathRule.SearchPropertyMappingUrl = authString2;
			break;
		case 6:
			pathRule.SetAccount(string.Empty, string.Empty, authType);
			break;
		default:
			ULS.SendTraceTag(1684697142u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot set the crawl rule credentials because of an invalid authentication type ('{0}').", authType);
			throw new InvalidEnumArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlRuleAuthenticationType));
		}
		if (lastModified != DateTime.MinValue)
		{
			pathRule.AccountLastModified = lastModified;
		}
		ULSEvent.eventAdminAudit_RuleModified.Send(pathRule.Path, currentUser);
	}

	internal SiteRestrictionInternal[] GetSiteRestrictionList()
	{
		return GetSiteRestrictionList(versionStamp);
	}

	internal SiteRestrictionInternal[] GetSiteRestrictionList(int versionIn)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.GetSiteRestrictionList(versionIn), delegate
		{
			IGatherAdmin gather = Project.Gather;
			List<SiteRestrictionInternal> list = new List<SiteRestrictionInternal>();
			foreach (ISiteRestriction site in gather.Sites)
			{
				if (!(site.Name == "*"))
				{
					SiteRestrictionInternal siteRestrictionInternal = new SiteRestrictionInternal
					{
						name = site.Name
					};
					List<SitePathInternal> list2 = new List<SitePathInternal>();
					foreach (ISitePath2 path in site.Paths)
					{
						list2.Add(new SitePathInternal
						{
							path = path.Path,
							contentClass = path.ContentClass
						});
					}
					siteRestrictionInternal.paths = list2.ToArray();
					list.Add(siteRestrictionInternal);
				}
			}
			return list.ToArray();
		}, versionIn);
	}

	internal string AddSiteRestriction(string name)
	{
		versionStamp = IncrementVersion(versionStamp);
		return AddSiteRestriction(versionStamp, name);
	}

	internal string AddSiteRestriction(int versionIn, string name)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.AddSiteRestriction(versionIn, name), delegate
		{
			if (name == "*")
			{
				ULS.SendTraceTag(1684697144u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot add the '*' site restriciton through the internal OM.");
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotAddSiteRestriction));
			}
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites.Add(name, fIncluded: true);
			return siteRestriction.Name;
		});
	}

	internal void RemoveSiteRestriction(string name)
	{
		versionStamp = RemoveSiteRestriction(versionStamp, name);
	}

	internal int RemoveSiteRestriction(int versionIn, string name)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.RemoveSiteRestriction(versionIn, name), delegate
		{
			if (name == "*")
			{
				ULS.SendTraceTag(1684697145u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot remove the '*' site restriciton through the internal OM.");
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotRemoveAsteriskSitePath));
			}
			IGatherAdmin gather = Project.Gather;
			gather.Sites.Remove(name);
		}, versionIn);
	}

	internal string AddSitePath(string restrictionName, string path, string contentClass)
	{
		versionStamp = IncrementVersion(versionStamp);
		return AddSitePath(versionStamp, restrictionName, path, contentClass);
	}

	internal string AddSitePath(int versionIn, string restrictionName, string path, string contentClass)
	{
		return RunOnServer(() => SearchApplicationWebServiceProxy.AddSitePath(versionIn, restrictionName, path, contentClass), delegate
		{
			if (restrictionName == "*")
			{
				ULS.SendTraceTag(1684697392u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot add a rule to the '*' site restriction through the internal OM.");
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotAddSitePath));
			}
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites[restrictionName];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684697393u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot find the site restriction ('{0}') to add the rule to.", restrictionName);
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotFindSitePathForAdd), new object[1] { restrictionName }));
			}
			ISitePath2 sitePath = (ISitePath2)siteRestriction.Paths.Add(path, fIncluded: true);
			sitePath.ContentClass = contentClass;
			return sitePath.Path;
		});
	}

	internal void RemoveSitePath(string restrictionName, string path)
	{
		versionStamp = RemoveSitePath(versionStamp, restrictionName, path);
	}

	internal int RemoveSitePath(int versionIn, string restrictionName, string path)
	{
		return WriteAndReturnVersion(() => SearchApplicationWebServiceProxy.RemoveSitePath(versionIn, restrictionName, path), delegate
		{
			if (restrictionName == "*")
			{
				ULS.SendTraceTag(1684697394u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot remove a rule from the '*' site restriction through the internal OM.");
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotRemoveSitePath));
			}
			IGatherAdmin gather = Project.Gather;
			ISiteRestriction siteRestriction = gather.Sites[restrictionName];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684697395u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot find the site restriction ('{0}') to remove the rule from.", restrictionName);
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotFindSitePath), new object[1] { restrictionName }));
			}
			siteRestriction.Paths.Remove(path);
		}, versionIn);
	}

	internal string GetConnectorProperty(string name)
	{
		try
		{
			return RunOnServer(() => SearchApplicationWebServiceProxy.GetConnectorProperty(name), delegate
			{
				LogTrivialCall("GetConnectorProperty", name);
				AssertParameter("name", !string.IsNullOrEmpty(name));
				string fullConnectorPropertyName = GetFullConnectorPropertyName(name);
				return App.GetProperty(fullConnectorPropertyName) as string;
			});
		}
		catch (FileNotFoundException innerException)
		{
			throw new KeyNotFoundException(name, innerException);
		}
		catch (DeletedConcurrencyException ex)
		{
			throw ex.InnerException;
		}
	}

	internal void SetConnectorProperty(string name, string value)
	{
		RunVoidOnServer(delegate
		{
			SearchApplicationWebServiceProxy.SetConnectorProperty(name, value);
		}, delegate
		{
			LogCall("SetConnectorProperty", name, value);
			AssertParameter("name", !string.IsNullOrEmpty(name));
			string fullConnectorPropertyName = GetFullConnectorPropertyName(name);
			App.SetProperty(fullConnectorPropertyName, value);
		});
	}

	private string GetFullConnectorPropertyName(string name)
	{
		return FastConnectorPropertyNamePrefix + ":" + name;
	}

	internal Guid RegisterCrawlStore(SearchGathererDatabase database)
	{
		return RegisterCrawlStore(database.Name, database);
	}

	internal Guid RegisterCrawlStore(string name, SearchGathererDatabase database)
	{
		LogMajorCall("RegisterCrawlStore", name, database);
		AssertParameter("name", !string.IsNullOrEmpty(name) && name.Length < 256);
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RegisterCrawlStore"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters.Add("@CrawlStoreID", SqlDbType.UniqueIdentifier).Value = database.Id;
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlStoreDatabaseIsAlreadyRegistered), new object[1] { database.DisplayName }));
			}
		}
		return database.Id;
	}

	internal void SetConnectionString(Guid crawlStoreID, string connectionString)
	{
		AssertParameter("connectionString", !string.IsNullOrEmpty(connectionString) && connectionString.Length < 1024);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetConnectionString");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CrawlStoreID", SqlDbType.UniqueIdentifier).Value = crawlStoreID;
		sqlCommand.Parameters.Add("@ConnectionString", SqlDbType.NVarChar).Value = connectionString;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal Guid RegisterLinksStore(SearchLinksDatabase database)
	{
		return RegisterLinksStore(database.Name, database);
	}

	internal Guid RegisterLinksStore(string name, SearchLinksDatabase database)
	{
		LogMajorCall("RegisterLinksStore", name, database);
		AssertParameter("name", !string.IsNullOrEmpty(name) && name.Length < 256);
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RegisterLinksStore"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters.Add("@LinksStoreID", SqlDbType.UniqueIdentifier).Value = database.Id;
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LinksStoreDatabaseIsAlreadyRegistered), new object[1] { database.DisplayName }));
			}
		}
		return database.Id;
	}

	internal void DeleteCrawlStore(Guid crawlStoreId)
	{
		LogMajorCall("DeleteCrawlStore", crawlStoreId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteCrawlStore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CrawlStoreID", SqlDbType.UniqueIdentifier).Value = crawlStoreId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
		{
		case 1:
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CantDeleteCrawlStore));
		case 2:
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlStoreId), new object[1] { crawlStoreId.ToString() }));
		}
	}

	internal void DeleteLinksStore(Guid linksStoreId)
	{
		LogMajorCall("DeleteLinksStore", linksStoreId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteLinksStore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@LinksStoreID", SqlDbType.UniqueIdentifier).Value = linksStoreId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
		{
		case 1:
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CantDeleteLinksStore));
		case 2:
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidLinksStoreId), new object[1] { linksStoreId.ToString() }));
		}
	}

	internal void UpdateCrawlStoreId(Guid crawlStoreId, Guid newId, string newName)
	{
		LogMajorCall("UpdateCrawlStoreId", crawlStoreId, newId, newName);
		AssertParameter("newName", !string.IsNullOrEmpty(newName) && newName.Length < 256);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateCrawlStoreIdAfterRestore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CrawlStoreID", SqlDbType.UniqueIdentifier).Value = crawlStoreId;
		sqlCommand.Parameters.Add("@NewCrawlStoreID", SqlDbType.UniqueIdentifier).Value = newId;
		sqlCommand.Parameters.Add("@NewName", SqlDbType.NVarChar).Value = newName;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
		{
		case 1:
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlStoreDatabaseIsAlreadyRegistered), new object[1] { newName }));
		case 2:
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlStoreId), new object[1] { crawlStoreId.ToString() }));
		}
	}

	internal void UpdateLinksStoreId(Guid linksStoreId, Guid newId, string newName)
	{
		LogMajorCall("UpdateLinksStoreId", linksStoreId, newId, newName);
		AssertParameter("newName", !string.IsNullOrEmpty(newName) && newName.Length < 256);
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateLinksStoreIdAfterRestore"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@LinksStoreID", SqlDbType.UniqueIdentifier).Value = linksStoreId;
			sqlCommand.Parameters.Add("@NewLinksStoreID", SqlDbType.UniqueIdentifier).Value = newId;
			sqlCommand.Parameters.Add("@NewName", SqlDbType.NVarChar).Value = newName;
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
			switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
			{
			case 1:
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LinksStoreDatabaseIsAlreadyRegistered), new object[1] { newName }));
			case 2:
				throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidLinksStoreId), new object[1] { linksStoreId.ToString() }));
			}
		}
		string cmdText = "UPDATE dbo.MSSQLogPartitioning SET linksStoreID = '" + newId.ToString() + "' WHERE linksStoreID = '" + linksStoreId.ToString() + "'\r\n                    UPDATE dbo.MSSSearchAnalyticsPartitioning SET linksStoreID = '" + newId.ToString() + "' WHERE linksStoreID = '" + linksStoreId.ToString() + "'";
		using SqlCommand sqlCommand2 = new SqlCommand(cmdText);
		sqlCommand2.CommandType = CommandType.Text;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand2);
	}

	internal ReadOnlyCollection<CrawlStoreInfo> GetCrawlStores()
	{
		LogTrivialCall("GetCrawlStores");
		List<CrawlStoreInfo> list = new List<CrawlStoreInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetCrawlStores"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				list.Add(new CrawlStoreInfo((Guid)sqlDataReader["CrawlStoreID"], (string)sqlDataReader["Name"]));
			}
		}
		return new ReadOnlyCollection<CrawlStoreInfo>(list);
	}

	internal ReadOnlyCollection<LinksStoreInfo> GetLinksStores()
	{
		LogTrivialCall("GetLinksStores");
		List<LinksStoreInfo> list = new List<LinksStoreInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetLinksStores"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				list.Add(new LinksStoreInfo((Guid)sqlDataReader["LinksStoreID"], (string)sqlDataReader["Name"]));
			}
		}
		return new ReadOnlyCollection<LinksStoreInfo>(list);
	}

	internal IGatherApplication2 GetGathererAppByName(string appName)
	{
		IGatherManagerAdmin3 gatherManagerAdmin = (IGatherManagerAdmin3)new CGatheringManagerClass();
		IGatherApplications2 gatherApplications = (IGatherApplications2)gatherManagerAdmin.GatherApplications;
		return (IGatherApplication2)gatherApplications[appName];
	}

	internal Guid RegisterAnalyticsReportingStore(SearchAnalyticsReportingDatabase database)
	{
		return RegisterAnalyticsReportingStore(database.Name, database);
	}

	internal Guid RegisterAnalyticsReportingStore(string name, SearchAnalyticsReportingDatabase database)
	{
		LogMajorCall("RegisterAnalyticsReportingStore", name, database);
		AssertParameter("name", !string.IsNullOrEmpty(name) && name.Length < 256);
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RegisterAnalyticsReportingStore"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters.Add("@AnalyticsReportingStoreID", SqlDbType.UniqueIdentifier).Value = database.Id;
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AnalyticsReportingStoreDatabaseIsAlreadyRegistered), new object[1] { database.DisplayName }));
			}
		}
		return database.Id;
	}

	internal void DeleteAnalyticsReportingStore(Guid analyticsReportingStoreId)
	{
		LogMajorCall("DeleteAnalyticsReportingStore", analyticsReportingStoreId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteAnalyticsReportingStore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@AnalyticsReportingStoreID", SqlDbType.UniqueIdentifier).Value = analyticsReportingStoreId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
		{
		case 1:
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CantDeleteAnalyticsReportingStore));
		case 2:
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidAnalyticsReportingStoreId), new object[1] { analyticsReportingStoreId.ToString() }));
		}
	}

	internal void UpdateAnalyticsReportingStoreId(Guid analyticsReportingStoreId, Guid newId, string newName)
	{
		LogMajorCall("UpdateAnalyticsReportingStoreId", analyticsReportingStoreId, newId, newName);
		AssertParameter("newName", !string.IsNullOrEmpty(newName) && newName.Length < 256);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateAnalyticsReportingStoreIdAfterRestore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@AnalyticsReportingStoreID", SqlDbType.UniqueIdentifier).Value = analyticsReportingStoreId;
		sqlCommand.Parameters.Add("@NewAnalyticsReportingStoreID", SqlDbType.UniqueIdentifier).Value = newId;
		sqlCommand.Parameters.Add("@NewName", SqlDbType.NVarChar).Value = newName;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
		{
		case 1:
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AnalyticsReportingStoreDatabaseIsAlreadyRegistered), new object[1] { newName }));
		case 2:
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidAnalyticsReportingStoreId), new object[1] { analyticsReportingStoreId.ToString() }));
		}
	}

	internal ReadOnlyCollection<AnalyticsReportingStoreInfo> GetAnalyticsReportingStores()
	{
		LogTrivialCall("GetAnalyticsReportingStores");
		List<AnalyticsReportingStoreInfo> list = new List<AnalyticsReportingStoreInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetAnalyticsReportingStores"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				list.Add(new AnalyticsReportingStoreInfo((Guid)sqlDataReader["AnalyticsReportingStoreID"], (string)sqlDataReader["Name"]));
			}
		}
		return new ReadOnlyCollection<AnalyticsReportingStoreInfo>(list);
	}

	internal CrawlComponentInfo CreateCrawlComponent(string serverName, Guid serverId, string localStoragePath)
	{
		LogMajorCall("CreateCrawlComponent", serverName, serverId, localStoragePath);
		AssertParameter("serverName", !string.IsNullOrEmpty(serverName));
		AssertParameter("serverId", serverId != Guid.Empty);
		AssertParameter("localStoragePath", !string.IsNullOrEmpty(localStoragePath));
		CrawlComponentInfo crawlComponentInfo = new CrawlComponentInfo();
		crawlComponentInfo.serverName = serverName;
		crawlComponentInfo.localStoragePath = localStoragePath;
		crawlComponentInfo.desiredState = CrawlComponentState.Uninitialized;
		crawlComponentInfo.state = CrawlComponentState.Uninitialized;
		crawlComponentInfo.scopeCompilationId = 0;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CreateCrawlComponent");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ServerName", SqlDbType.NVarChar).Value = serverName;
		sqlCommand.Parameters.Add("@ServerID", SqlDbType.UniqueIdentifier).Value = serverId;
		sqlCommand.Parameters.Add("@LocalStoragePath", SqlDbType.NVarChar).Value = localStoragePath;
		sqlCommand.Parameters.Add("@DesiredState", SqlDbType.Int).Value = 0;
		sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@CrawlComponentNumber", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@Master", SqlDbType.Int).Direction = ParameterDirection.Output;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		crawlComponentInfo.id = (Guid)sqlCommand.Parameters["@CrawlComponentID"].Value;
		crawlComponentInfo.number = (int)sqlCommand.Parameters["@CrawlComponentNumber"].Value;
		crawlComponentInfo.master = (int)sqlCommand.Parameters["@Master"].Value == 1;
		return crawlComponentInfo;
	}

	internal void DeleteCrawlComponent(Guid crawlComponentId)
	{
		LogMajorCall("DeleteCrawlComponent", crawlComponentId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteCrawlComponent");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Value = crawlComponentId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		int num2 = num;
		if (num2 == 1)
		{
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlComponentId), new object[1] { crawlComponentId.ToString() }));
		}
	}

	internal void UpdateCrawlComponentAfterRestore(Guid crawlComponentId, string serverName, string localStoragePath)
	{
		LogMajorCall("UpdateCrawlComponentAfterRestore", crawlComponentId, serverName, localStoragePath);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateCrawlComponentAfterRestore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Value = crawlComponentId;
		sqlCommand.Parameters.Add("@NewServerName", SqlDbType.NVarChar).Value = serverName;
		sqlCommand.Parameters.Add("@NewLocalStoragePath", SqlDbType.NVarChar).Value = localStoragePath;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		int num2 = num;
		if (num2 == 1)
		{
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlComponentId), new object[1] { crawlComponentId.ToString() }));
		}
	}

	internal CrawlComponentInfo GetCrawlComponent(Guid crawlComponentId)
	{
		LogTrivialCall("GetCrawlComponent", crawlComponentId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetCrawlComponent");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Value = crawlComponentId;
		sqlCommand.CommandTimeout = 86400;
		using SqlDataReader reader = SearchAdminDatabase.ExecuteReader(sqlCommand);
		if (!TryReadCrawlComponent(reader, out var info))
		{
			string text = $"There is no crawl component with ID {crawlComponentId}.";
			Log(text);
			throw new KeyNotFoundException(text);
		}
		return info;
	}

	internal ReadOnlyCollection<CrawlComponentInfo> GetCrawlComponents()
	{
		LogTrivialCall("GetCrawlComponents");
		List<CrawlComponentInfo> list = new List<CrawlComponentInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetCrawlComponents"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader reader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			CrawlComponentInfo info;
			while (TryReadCrawlComponent(reader, out info))
			{
				list.Add(info);
			}
		}
		return new ReadOnlyCollection<CrawlComponentInfo>(list);
	}

	internal void ReportCrawlComponentState(Guid crawlComponentId, CrawlComponentState state)
	{
		LogTrivialCall("ReportCrawlComponentState", crawlComponentId, state);
		AssertParameter("state", Enum.IsDefined(typeof(CrawlComponentState), state));
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportCrawlComponentState");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Value = crawlComponentId;
		sqlCommand.Parameters.Add("@State", SqlDbType.NVarChar).Value = (int)state;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void UpdateCrawlComponent(Guid crawlComponentId, bool master, CrawlComponentState desiredState)
	{
		LogCall("UpdateCrawlComponent", crawlComponentId, master, desiredState);
		AssertParameter("desiredState", Enum.IsDefined(typeof(CrawlComponentState), desiredState));
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateCrawlComponent");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Value = crawlComponentId;
		sqlCommand.Parameters.Add("@Master", SqlDbType.Int).Value = (master ? 1 : 0);
		sqlCommand.Parameters.Add("@DesiredState", SqlDbType.Int).Value = (int)desiredState;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		if (num == 1)
		{
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlComponentId), new object[1] { crawlComponentId.ToString() }));
		}
	}

	internal bool WaitForCrawlComponentState(Guid crawlComponentId, CrawlComponentState state)
	{
		LogCall("WaitForCrawlComponentState", crawlComponentId, state);
		AssertParameter("state", Enum.IsDefined(typeof(CrawlComponentState), state));
		CrawlComponentInfo crawlComponent = GetCrawlComponent(crawlComponentId);
		int num = 0;
		while (crawlComponent.state != state)
		{
			if (crawlComponent.desiredState != state)
			{
				return false;
			}
			Thread.Sleep(1000);
			num++;
			if (num % 60 == 0)
			{
				Log("WaitForCrawlComponentState: waiting {0} seconds", num);
			}
			crawlComponent = GetCrawlComponent(crawlComponentId);
		}
		return true;
	}

	internal void SetCrawlComponentServer(Guid id, string serverName, Guid serverId)
	{
		LogCall("SetCrawlComponentServer", id, serverName, serverId);
		int num;
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetCrawlComponentServer"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Value = id;
			sqlCommand.Parameters.Add("@ServerName", SqlDbType.NVarChar).Value = ToDBNull(serverName);
			sqlCommand.Parameters.Add("@serverID", SqlDbType.UniqueIdentifier).Value = ToDBNull((serverId == Guid.Empty) ? null : ((object)serverId));
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
			num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		}
		if (num == 1)
		{
			throw new KeyNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlComponentId), new object[1] { id.ToString() }));
		}
	}

	internal void SetCrawlComponentServerName(Guid id, string serverName)
	{
		SetCrawlComponentServer(id, serverName, Guid.Empty);
	}

	internal void SetCrawlComponentServerId(Guid id, Guid serverId)
	{
		SetCrawlComponentServer(id, null, serverId);
	}

	internal AdminComponentInfo GetAdminComponent()
	{
		LogTrivialCall("GetAdminComponent");
		TopologyInfo topology = GetTopology();
		return topology.adminComponent;
	}

	internal TopologyInfo GetTopology()
	{
		TopologyInfo topologyInfo = new TopologyInfo();
		topologyInfo.adminComponent = new AdminComponentInfo();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetTopology"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				object obj = sqlDataReader["DesiredAdminServerName"];
				topologyInfo.adminComponent.desiredServerName = ((obj == DBNull.Value) ? null : ((string)obj));
				topologyInfo.adminComponent.desiredServerId = ToGuid(sqlDataReader["DesiredAdminServerID"]);
				obj = sqlDataReader["DesiredAdminLocalStoragePath"];
				topologyInfo.adminComponent.desiredLocalStoragePath = ((obj == DBNull.Value) ? null : ((string)obj));
				obj = sqlDataReader["AdminServerName"];
				topologyInfo.adminComponent.serverName = ((obj == DBNull.Value) ? null : ((string)obj));
				topologyInfo.adminComponent.serverId = ToGuid(sqlDataReader["AdminServerID"]);
				obj = sqlDataReader["AdminLocalStoragePath"];
				topologyInfo.adminComponent.localStoragePath = ((obj == DBNull.Value) ? null : ((string)obj));
				obj = sqlDataReader["SettingsInRegistry"];
				topologyInfo.adminComponent.settingsInRegistry = obj != DBNull.Value && (int)obj == 1;
			}
		}
		return topologyInfo;
	}

	internal void ReportAdminComponentState(string serverName, Guid serverId, string localStoragePath, bool settingsInRegistry)
	{
		LogCall("ReportAdminComponentState", serverName, serverId, localStoragePath);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportAdminComponentState");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@AdminServerName", SqlDbType.NVarChar).Value = ((serverName != null) ? ((IConvertible)serverName) : ((IConvertible)DBNull.Value));
		sqlCommand.Parameters.Add("@AdminServerID", SqlDbType.UniqueIdentifier).Value = ((serverId != Guid.Empty) ? ((object)serverId) : DBNull.Value);
		sqlCommand.Parameters.Add("@AdminLocalStoragePath", SqlDbType.NVarChar).Value = ((localStoragePath != null) ? ((IConvertible)localStoragePath) : ((IConvertible)DBNull.Value));
		sqlCommand.Parameters.Add("@SettingsInRegistry", SqlDbType.Int).Value = (settingsInRegistry ? 1 : 0);
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void UpdateAdminComponent(string serverName, Guid serverId, string localStoragePath, bool? settingsInRegistry)
	{
		LogCall("UpdateAdminComponent", serverName, localStoragePath);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateTopology");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@DesiredAdminServerName", SqlDbType.NVarChar).Value = ToDBNull(serverName);
		sqlCommand.Parameters.Add("@DesiredAdminServerID", SqlDbType.UniqueIdentifier).Value = serverId;
		sqlCommand.Parameters.Add("@DesiredAdminLocalStoragePath", SqlDbType.NVarChar).Value = ToDBNull(localStoragePath);
		sqlCommand.Parameters.Add("@SettingsInRegistry", SqlDbType.Int).Value = ToDBNull(settingsInRegistry);
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal bool WaitForAdminComponentChange(Guid serverId, string localStoragePath)
	{
		return WaitForAdminComponentChange(serverId, localStoragePath, TimeSpan.MaxValue);
	}

	internal bool WaitForAdminComponentChange(Guid serverId, string localStoragePath, TimeSpan timeout)
	{
		LogCall("WaitForAdminComponentChange", serverId, localStoragePath);
		AdminComponentInfo adminComponent = GetAdminComponent();
		int num = 0;
		DateTime dateTime = ((timeout == TimeSpan.MaxValue) ? DateTime.MaxValue : (DateTime.UtcNow + timeout));
		while (adminComponent.serverId != serverId || !string.Equals(adminComponent.localStoragePath, localStoragePath, StringComparison.OrdinalIgnoreCase))
		{
			if (adminComponent.desiredServerId != serverId || !string.Equals(adminComponent.desiredLocalStoragePath, localStoragePath, StringComparison.OrdinalIgnoreCase))
			{
				return false;
			}
			if (DateTime.UtcNow > dateTime)
			{
				return false;
			}
			Thread.Sleep(1000);
			num++;
			if (num % 60 == 0)
			{
				Log("WaitForAdminComponentChange: waiting {0} seconds", num);
			}
			adminComponent = GetAdminComponent();
		}
		return true;
	}

	internal void UpdateAdminComponentAfterRestore(string serverName, string localStoragePath)
	{
		LogCall("UpdateAdminComponentAfterRestore", serverName, localStoragePath);
		AssertParameter("serverName", !string.IsNullOrEmpty(serverName));
		AssertParameter("localStoragePath", !string.IsNullOrEmpty(localStoragePath));
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateAdminComponentAfterRestore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@DesiredAdminServerName", SqlDbType.NVarChar).Value = serverName;
		sqlCommand.Parameters.Add("@DesiredAdminLocalStoragePath", SqlDbType.NVarChar).Value = localStoragePath;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void SetAdminComponentServer(string serverName, Guid serverId, string desiredServerName, Guid desiredServerId)
	{
		LogCall("SetAdminComponentServer", serverName, serverId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetAdminComponentServer");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@AdminServerName", SqlDbType.NVarChar).Value = ToDBNull(serverName);
		sqlCommand.Parameters.Add("@AdminServerID", SqlDbType.UniqueIdentifier).Value = ToDBNull((serverId == Guid.Empty) ? null : ((object)serverId));
		sqlCommand.Parameters.Add("@DesiredAdminServerName", SqlDbType.NVarChar).Value = ToDBNull(desiredServerName);
		sqlCommand.Parameters.Add("@DesiredAdminServerID", SqlDbType.UniqueIdentifier).Value = ToDBNull((desiredServerId == Guid.Empty) ? null : ((object)desiredServerId));
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void SetAdminComponentServerName(string serverName)
	{
		SetAdminComponentServer(serverName, Guid.Empty, null, Guid.Empty);
	}

	internal void SetAdminComponentServerId(Guid serverId)
	{
		SetAdminComponentServer(null, serverId, null, Guid.Empty);
	}

	internal void SetAdminComponentDesiredServerName(string desiredServerName)
	{
		SetAdminComponentServer(null, Guid.Empty, desiredServerName, Guid.Empty);
	}

	internal void SetAdminComponentDesiredServerId(Guid desiredServerId)
	{
		SetAdminComponentServer(null, Guid.Empty, null, desiredServerId);
	}

	internal static void StartAdminComponent(string serverName, AdminComponent crawlerAdmin)
	{
		if (crawlerAdmin.Initialized)
		{
			ULS.SendTraceTag(2101661u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The crawler admin in already running in server : {0}", crawlerAdmin.ServerName);
			return;
		}
		ULS.SendTraceTag(2101662u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting the crawler admin in server : {0}", serverName);
		SearchServiceInstance serviceInstanceOnServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstanceOnServer<SearchServiceInstance>(serverName);
		crawlerAdmin.RequestMove(serviceInstanceOnServer, serviceInstanceOnServer.DefaultIndexLocation);
		TimeSpan timeSpan = TimeSpan.FromMinutes(20.0);
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (!crawlerAdmin.Initialized || stopwatch.ElapsedMilliseconds < timeSpan.Milliseconds)
		{
			ULS.SendTraceTag(2101663u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Waiting for crawler admin to be Initiazlied. Elapsed time : {0} seconds", stopwatch.ElapsedMilliseconds / 1000);
			Thread.Sleep(10000);
		}
		if (!crawlerAdmin.Initialized)
		{
			throw new InvalidOperationException("Failed to start crawler admin in server : " + crawlerAdmin.ServerName);
		}
		ULS.SendTraceTag(2101664u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Crawler admin started in server {0} successfully", crawlerAdmin.ServerName);
	}

	internal static string MakeCrawlComponentName(SearchServiceApplication searchApp, int componentId)
	{
		return MakeCrawlComponentName(searchApp.ApplicationName, componentId);
	}

	internal static string MakeCrawlComponentName(string searchAppName, int componentId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(searchAppName);
		stringBuilder.Append("-crawl-");
		stringBuilder.Append(componentId.ToString(CultureInfo.InvariantCulture));
		return stringBuilder.ToString();
	}

	internal static string MakeAdminComponentName(SearchServiceApplication searchApp)
	{
		return searchApp.ApplicationName;
	}

	internal static bool IsAdminComponentName(string gathererApplicationName)
	{
		return Regex.IsMatch(gathererApplicationName, "^([0-9a-fA-F]){8}-([0-9a-fA-F]){4}-([0-9a-fA-F]){4}-([0-9a-fA-F]){4}-([0-9a-fA-F]){12}$");
	}

	private static bool TryReadCrawlComponent(SqlDataReader reader, out CrawlComponentInfo info)
	{
		if (!reader.Read())
		{
			info = null;
			return false;
		}
		info = new CrawlComponentInfo();
		info.id = (Guid)reader["CrawlComponentID"];
		info.number = (int)reader["CrawlComponentNumber"];
		info.serverName = (string)reader["ServerName"];
		info.serverId = ToGuid(reader["ServerID"]);
		info.localStoragePath = (string)reader["LocalStoragePath"];
		info.master = (int)reader["Master"] == 1;
		info.desiredState = (CrawlComponentState)(int)reader["DesiredState"];
		info.desiredStateSetTime = (DateTime)reader["DesiredStateSetTime"];
		info.state = (CrawlComponentState)(int)reader["State"];
		info.scopeCompilationId = (int)GetValue(reader["ScopeCompilationID"], 0);
		object obj = reader["ReportTime"];
		if (obj != DBNull.Value)
		{
			info.reportTime = (DateTime)obj;
		}
		else
		{
			info.reportTime = DateTime.MinValue;
		}
		return true;
	}

	private static object ToDBNull(object value)
	{
		if (value != null)
		{
			return value;
		}
		return DBNull.Value;
	}

	private static object ToNull(object value)
	{
		if (value == DBNull.Value)
		{
			return null;
		}
		return value;
	}

	private static object GetValue(object columnValue, object defaultValue)
	{
		if (columnValue != DBNull.Value)
		{
			return columnValue;
		}
		return defaultValue;
	}

	private static DateTime ToDateTime(object columnValue)
	{
		return (DateTime)GetValue(columnValue, DateTime.MinValue);
	}

	private static Guid ToGuid(object columnValue)
	{
		return (Guid)GetValue(columnValue, Guid.Empty);
	}

	private static bool ToBoolean(object columnValue)
	{
		return (int)GetValue(columnValue, 0) != 0;
	}

	private static string ToString(object columnValue)
	{
		return (string)GetValue(columnValue, null);
	}

	internal ReadOnlyCollection<CommandInfo> GetAllCommands()
	{
		LogTrivialCall("GetAllCommands");
		List<CommandInfo> list = new List<CommandInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetAllCommands"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader reader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			CommandInfo info;
			while (TryReadCommandInfo(reader, out info))
			{
				list.Add(info);
			}
		}
		return new ReadOnlyCollection<CommandInfo>(list);
	}

	internal ReadOnlyCollection<CommandInfo> GetCommands(string objectName)
	{
		LogTrivialCall("GetCommands", objectName);
		AssertParameter(objectName, !string.IsNullOrEmpty(objectName));
		List<CommandInfo> list = new List<CommandInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetCommands"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ObjectName", SqlDbType.NVarChar).Value = objectName;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader reader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			CommandInfo info;
			while (TryReadCommandInfo(reader, out info))
			{
				list.Add(info);
			}
		}
		return new ReadOnlyCollection<CommandInfo>(list);
	}

	internal ReadOnlyCollection<CommandInfo> GetIncompleteCommands(string objectName)
	{
		LogTrivialCall("GetIncompleteCommands", objectName);
		AssertParameter(objectName, !string.IsNullOrEmpty(objectName));
		List<CommandInfo> list = new List<CommandInfo>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetIncompleteCommands"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ObjectName", SqlDbType.NVarChar).Value = objectName;
			sqlCommand.CommandTimeout = 86400;
			using SqlDataReader reader = SearchAdminDatabase.ExecuteReader(sqlCommand);
			CommandInfo info;
			while (TryReadCommandInfo(reader, out info))
			{
				list.Add(info);
			}
		}
		return new ReadOnlyCollection<CommandInfo>(list);
	}

	internal CommandInfo CreateCommand(string objectName, string description)
	{
		LogCall("CreateCommand", objectName, description);
		AssertParameter("objectName", !string.IsNullOrEmpty(objectName));
		AssertParameter("description", !string.IsNullOrEmpty(description));
		CommandInfo commandInfo = new CommandInfo();
		commandInfo.objectName = objectName;
		commandInfo.description = description;
		commandInfo.createdUtcTime = DateTime.UtcNow;
		commandInfo.completed = false;
		commandInfo.completedUtcTime = DateTime.MinValue;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CreateCommand");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ObjectName", SqlDbType.NVarChar).Value = commandInfo.objectName;
		sqlCommand.Parameters.Add("@Description", SqlDbType.NVarChar).Value = commandInfo.description;
		sqlCommand.Parameters.Add("@CreatedUtcTime", SqlDbType.DateTime).Value = commandInfo.createdUtcTime;
		sqlCommand.Parameters.Add("@CommandID", SqlDbType.BigInt).Direction = ParameterDirection.Output;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		commandInfo.id = (long)sqlCommand.Parameters["@CommandID"].Value;
		return commandInfo;
	}

	internal void ReportCommandCompleted(CommandInfo command)
	{
		LogCall("ReportCommandCompleted", command);
		AssertParameter("command", command != null);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportCommandCompleted");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@CommandID", SqlDbType.BigInt).Value = command.id;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void DeleteAllCommands()
	{
		LogTrivialCall("DeleteAllCommands");
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteAllCommands");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void DeleteCommands(string objectName)
	{
		LogTrivialCall("DeleteCommands", objectName);
		AssertParameter(objectName, !string.IsNullOrEmpty(objectName));
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteCommands");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ObjectName", SqlDbType.NVarChar).Value = objectName;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void DeleteCompletedCommands(string objectName)
	{
		LogTrivialCall("DeleteCompletedCommands");
		AssertParameter(objectName, !string.IsNullOrEmpty(objectName));
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteCompletedCommands");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ObjectName", SqlDbType.NVarChar).Value = objectName;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	private static bool TryReadCommandInfo(SqlDataReader reader, out CommandInfo info)
	{
		if (!reader.Read())
		{
			info = null;
			return false;
		}
		info = new CommandInfo();
		info.id = (long)reader["CommandID"];
		info.objectName = (string)reader["ObjectName"];
		info.description = (string)reader["Description"];
		info.createdUtcTime = ToDateTime(reader["CreatedUtcTime"]);
		info.completed = ToBoolean(reader["Completed"]);
		info.completedUtcTime = ToDateTime(reader["CompletedUtcTime"]);
		return true;
	}

	public TopologyActivationActionInfo CreateTopologyActivationAction(string name, Guid topologyId)
	{
		LogTrivialCall("CreateTopologyActivationAction", name, topologyId);
		TopologyActivationActionInfo topologyActivationActionInfo = null;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CreateTopologyActivationAction");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
		sqlCommand.Parameters.Add("@TopologyID", SqlDbType.UniqueIdentifier).Value = topologyId;
		sqlCommand.Parameters.Add("@ActionID", SqlDbType.Int).Direction = ParameterDirection.Output;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		if (num == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyActivationActionAlreadyExists), new object[1] { name });
			throw new InvalidOperationException(message);
		}
		int id = (int)sqlCommand.Parameters["@ActionID"].Value;
		topologyActivationActionInfo = new TopologyActivationActionInfo();
		topologyActivationActionInfo.id = id;
		topologyActivationActionInfo.name = name;
		topologyActivationActionInfo.topologyId = topologyId;
		topologyActivationActionInfo.state = TopologyActivationActionState.NotStarted;
		topologyActivationActionInfo.startedTime = null;
		topologyActivationActionInfo.finishedTime = null;
		return topologyActivationActionInfo;
	}

	public void UpdateTopologyActivationAction(int actionId, TopologyActivationActionState state)
	{
		LogTrivialCall("UpdateTopologyActivationAction", actionId, state);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateTopologyActivationAction");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ActionID", SqlDbType.Int).Value = actionId;
		sqlCommand.Parameters.Add("@NewState", SqlDbType.SmallInt).Value = (short)state;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		switch ((int)sqlCommand.Parameters["@ReturnValue"].Value)
		{
		case 1:
		{
			string message2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidTopologyActivationActionId), new object[1] { actionId.ToString() });
			throw new KeyNotFoundException(message2);
		}
		case 2:
		case 3:
		case 4:
		case 5:
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotChangeTopologyActivationActionState), new object[2]
			{
				actionId.ToString(),
				state.ToString()
			});
			throw new InvalidOperationException(message);
		}
		}
	}

	public List<TopologyActivationActionInfo> GetTopologyActivationActions(Guid topologyId)
	{
		LogTrivialCall("GetTopologyActivationActions", topologyId);
		List<TopologyActivationActionInfo> list = new List<TopologyActivationActionInfo>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetTopologyActivationActions");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TopologyID", SqlDbType.UniqueIdentifier).Value = topologyId;
		sqlCommand.CommandTimeout = 86400;
		SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				TopologyActivationActionInfo topologyActivationActionInfo = new TopologyActivationActionInfo();
				topologyActivationActionInfo.id = (int)sqlDataReader["ActionID"];
				topologyActivationActionInfo.name = (string)sqlDataReader["Name"];
				topologyActivationActionInfo.topologyId = (Guid)sqlDataReader["TopologyID"];
				topologyActivationActionInfo.state = (TopologyActivationActionState)(short)sqlDataReader["State"];
				object obj = sqlDataReader["StartedTime"];
				if (obj != DBNull.Value)
				{
					topologyActivationActionInfo.startedTime = (DateTime)obj;
				}
				object obj2 = sqlDataReader["FinishedTime"];
				if (obj2 != DBNull.Value)
				{
					topologyActivationActionInfo.finishedTime = (DateTime)obj2;
				}
				list.Add(topologyActivationActionInfo);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	public void DeleteTopologyActivationAction(int actionId)
	{
		LogTrivialCall("DeleteTopologyActivationAction", actionId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteTopologyActivationAction");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ActionID", SqlDbType.Int).Value = actionId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		int num2 = num;
		if (num2 == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidTopologyActivationActionId), new object[1] { actionId.ToString() });
			throw new KeyNotFoundException(message);
		}
	}

	public void DeleteTopologyActivationActions(Guid topologyId)
	{
		LogTrivialCall("DeleteTopologyActivationActions", topologyId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteTopologyActivationActions");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TopologyID", SqlDbType.UniqueIdentifier).Value = topologyId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	public RefactoringTaskInfo CreateRefactoringTask(int actionId, string taskType, Guid sourceComponentId, Guid destinationComponentId, long startDocId, long endDocId, IEnumerable<int> parts)
	{
		LogTrivialCall("CreateRefactoringTask", actionId, taskType, sourceComponentId, destinationComponentId);
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<root>");
		foreach (int part in parts)
		{
			stringBuilder.Append("<part>");
			stringBuilder.Append(part.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("</part>");
		}
		stringBuilder.Append("</root>");
		RefactoringTaskInfo refactoringTaskInfo = null;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CreateRefactoringTask");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ActionID", SqlDbType.Int).Value = actionId;
		sqlCommand.Parameters.Add("@TaskType", SqlDbType.NVarChar).Value = taskType;
		sqlCommand.Parameters.Add("@SourceComponentID", SqlDbType.UniqueIdentifier).Value = sourceComponentId;
		sqlCommand.Parameters.Add("@DestinationComponentID", SqlDbType.UniqueIdentifier).Value = destinationComponentId;
		sqlCommand.Parameters.Add("@StartDocID", SqlDbType.BigInt).Value = startDocId;
		sqlCommand.Parameters.Add("@EndDocID", SqlDbType.BigInt).Value = endDocId;
		sqlCommand.Parameters.Add("@PartsXml", SqlDbType.NText).Value = stringBuilder.ToString();
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Direction = ParameterDirection.Output;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		if (num == 1)
		{
			string message = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidTopologyActivationActionId), new object[1] { actionId });
			throw new KeyNotFoundException(message);
		}
		int id = (int)sqlCommand.Parameters["@TaskID"].Value;
		refactoringTaskInfo = new RefactoringTaskInfo();
		refactoringTaskInfo.id = id;
		refactoringTaskInfo.actionId = actionId;
		refactoringTaskInfo.taskType = taskType;
		refactoringTaskInfo.taskAssignedTime = DateTime.UtcNow;
		refactoringTaskInfo.sourceComponentId = sourceComponentId;
		refactoringTaskInfo.destinationComponentId = destinationComponentId;
		refactoringTaskInfo.currentDocId = startDocId;
		refactoringTaskInfo.endDocId = endDocId;
		return refactoringTaskInfo;
	}

	public List<RefactoringTaskInfo> GetRefactoringTasks(int? actionId, string taskType)
	{
		LogTrivialCall("GetRefactoringTasks", actionId, taskType);
		List<RefactoringTaskInfo> list = new List<RefactoringTaskInfo>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetRefactoringTasks");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 86400;
		sqlCommand.Parameters.Add("@TaskType", SqlDbType.NVarChar).Value = ((taskType != null) ? ((IConvertible)taskType) : ((IConvertible)DBNull.Value));
		sqlCommand.Parameters.Add("@ActionID", SqlDbType.Int).Value = (actionId.HasValue ? ((object)actionId.Value) : DBNull.Value);
		SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				RefactoringTaskInfo item = ReadRefactoringTask(sqlDataReader);
				list.Add(item);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	public List<RefactoringTaskInfo> GetRefactoringTasks()
	{
		return GetRefactoringTasks(null, null);
	}

	public RefactoringTaskInfo GetRefactoringTask(int taskId, out List<int> parts)
	{
		LogTrivialCall("GetRefactoringTask", taskId);
		RefactoringTaskInfo result = null;
		parts = new List<int>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetRefactoringTask");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 86400;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
		try
		{
			if (sqlDataReader.Read())
			{
				result = ReadRefactoringTask(sqlDataReader);
			}
			sqlDataReader.NextResult();
			while (sqlDataReader.Read())
			{
				parts.Add((int)sqlDataReader["Part"]);
			}
			return result;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	public void ReportRefactoringTask(int taskId, long currentDocId, long endDocId, int successfullyCopied, int totalToCopy, RefactoringTaskState taskState)
	{
		LogTrivialCall("ReportRefactoringTask", taskId, successfullyCopied, totalToCopy, (int)taskState);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportRefactoringTask");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		sqlCommand.Parameters.Add("@CurrentDocID", SqlDbType.BigInt).Value = currentDocId;
		sqlCommand.Parameters.Add("@EndDocID", SqlDbType.BigInt).Value = endDocId;
		sqlCommand.Parameters.Add("@SuccessfullyCopied", SqlDbType.Int).Value = successfullyCopied;
		sqlCommand.Parameters.Add("@TotalToCopy", SqlDbType.Int).Value = totalToCopy;
		sqlCommand.Parameters.Add("@TaskState", SqlDbType.Int).Value = (int)taskState;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		if (num == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskId), new object[1] { taskId });
			throw new KeyNotFoundException(message);
		}
	}

	public void ReportRefactoringTask(int taskId, long currentDocId, RefactoringTaskState taskState)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportCurrendDocID");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		sqlCommand.Parameters.Add("@CurrentDocID", SqlDbType.BigInt).Value = currentDocId;
		sqlCommand.Parameters.Add("@TaskState", SqlDbType.Int).Value = (int)taskState;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	public void DeleteRefactoringTask(int taskId)
	{
		LogTrivialCall("DeleteRefactoringTask", taskId);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteRefactoringTask");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		if (num == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskId), new object[1] { taskId.ToString() });
			throw new KeyNotFoundException(message);
		}
	}

	public void ReportRefactoringTaskError(int taskId, string errorMessage)
	{
		LogTrivialCall("ReportRefactoringTaskError", taskId, errorMessage);
		if (errorMessage.Length > 1024)
		{
			errorMessage = errorMessage.Substring(0, 1024);
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportRefactoringTaskError");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		sqlCommand.Parameters.Add("@ErrorDescription", SqlDbType.NVarChar).Value = errorMessage;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		int num2 = num;
		if (num2 == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskId), new object[1] { taskId.ToString() });
			throw new KeyNotFoundException(message);
		}
	}

	private RefactoringTaskInfo ReadRefactoringTask(SqlDataReader reader)
	{
		RefactoringTaskInfo refactoringTaskInfo = new RefactoringTaskInfo();
		refactoringTaskInfo.id = (int)reader["TaskID"];
		refactoringTaskInfo.actionId = (int)reader["ActionID"];
		refactoringTaskInfo.taskAssignedTime = (DateTime)reader["TaskAssignedTime"];
		refactoringTaskInfo.sourceComponentId = (Guid)reader["SourceComponentID"];
		refactoringTaskInfo.destinationComponentId = (Guid)reader["DestinationComponentID"];
		refactoringTaskInfo.taskType = (string)reader["TaskType"];
		refactoringTaskInfo.currentDocId = (long)reader["CurrentDocID"];
		refactoringTaskInfo.endDocId = (long)reader["EndDocID"];
		refactoringTaskInfo.successfullyCopied = (int)reader["SuccessfullyCopied"];
		refactoringTaskInfo.totalToCopy = (int)reader["TotalToCopy"];
		refactoringTaskInfo.taskState = (RefactoringTaskState)reader["TaskState"];
		return refactoringTaskInfo;
	}

	public RefactoringTaskBatchInfo CreateRefactoringTaskBatch(int taskId, long startDocId, long endDocId, int numOfDocs, string serverName)
	{
		LogTrivialCall("CreateRefactoringTaskBatch", taskId, startDocId, endDocId, serverName);
		RefactoringTaskBatchInfo refactoringTaskBatchInfo = null;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CreateRefactoringTaskBatch");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		sqlCommand.Parameters.Add("@StartDocID", SqlDbType.BigInt).Value = startDocId;
		sqlCommand.Parameters.Add("@EndDocID", SqlDbType.BigInt).Value = endDocId;
		sqlCommand.Parameters.Add("@NumOfDocs", SqlDbType.Int).Value = numOfDocs;
		sqlCommand.Parameters.Add("@ServerName", SqlDbType.NVarChar).Value = ((serverName == null) ? ((IConvertible)DBNull.Value) : ((IConvertible)serverName));
		sqlCommand.Parameters.Add("@BatchID", SqlDbType.Int).Direction = ParameterDirection.Output;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		if (num == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskId), new object[1] { taskId });
			throw new KeyNotFoundException(message);
		}
		int id = (int)sqlCommand.Parameters["@BatchID"].Value;
		refactoringTaskBatchInfo = new RefactoringTaskBatchInfo();
		refactoringTaskBatchInfo.id = id;
		refactoringTaskBatchInfo.taskId = taskId;
		refactoringTaskBatchInfo.startDocId = startDocId;
		refactoringTaskBatchInfo.endDocId = endDocId;
		refactoringTaskBatchInfo.numOfDocs = numOfDocs;
		refactoringTaskBatchInfo.serverName = serverName;
		return refactoringTaskBatchInfo;
	}

	public List<RefactoringTaskBatchInfo> GetRefactoringTaskBatches(int taskId, long startDocId)
	{
		LogTrivialCall("GetRefactoringTaskBatches", taskId, startDocId);
		List<RefactoringTaskBatchInfo> list = new List<RefactoringTaskBatchInfo>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetRefactoringTaskBatches");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 86400;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		sqlCommand.Parameters.Add("@StartDocID", SqlDbType.BigInt).Value = startDocId;
		SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				RefactoringTaskBatchInfo item = ReadRefactoringTaskBatch(sqlDataReader);
				list.Add(item);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	public void GetRefactoringTaskInfo(int taskId, out long currentDocID, out long lastScheduled)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetRefactoringTaskBatchesInfo");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TaskID", SqlDbType.Int).Value = taskId;
		sqlCommand.Parameters.Add("@CurrentDocID", SqlDbType.BigInt).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@LastScheduled", SqlDbType.BigInt).Direction = ParameterDirection.Output;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		currentDocID = (long)sqlCommand.Parameters["@CurrentDocID"].Value;
		lastScheduled = (long)sqlCommand.Parameters["@LastScheduled"].Value;
	}

	public List<RefactoringTaskBatchInfo> GetActiveRefactoringTaskBatches(string serverName, int count, int maxErrorCount)
	{
		LogTrivialCall("GetActiveRefactoringTaskBatches", serverName);
		List<RefactoringTaskBatchInfo> list = new List<RefactoringTaskBatchInfo>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetActiveRefactoringTaskBatches");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 86400;
		sqlCommand.Parameters.Add("@ServerName", SqlDbType.NVarChar).Value = serverName;
		sqlCommand.Parameters.Add("@BatchesCount", SqlDbType.Int).Value = count;
		sqlCommand.Parameters.Add("@MaxErrorCount", SqlDbType.Int).Value = maxErrorCount;
		SqlDataReader sqlDataReader = SearchAdminDatabase.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				RefactoringTaskBatchInfo item = ReadRefactoringTaskBatch(sqlDataReader);
				list.Add(item);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	public void ReportRefactoringTaskBatch(int batchId, RefactoringTaskBatchState state)
	{
		LogTrivialCall("ReportRefactoringTaskBatch", batchId, state);
		int num = 40;
		int num2 = 0;
		while (true)
		{
			try
			{
				using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportRefactoringTaskBatch");
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
				sqlCommand.Parameters.Add("@BatchID", SqlDbType.Int).Value = batchId;
				sqlCommand.Parameters.Add("@NewState", SqlDbType.SmallInt).Value = (short)state;
				SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
				int num3 = (int)sqlCommand.Parameters["@ReturnValue"].Value;
				int num4 = num3;
				if (num4 == 1)
				{
					string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskBatchId), new object[1] { batchId.ToString() });
					throw new KeyNotFoundException(message);
				}
				break;
			}
			catch (SqlException)
			{
				if (num2 == num)
				{
					throw;
				}
				Thread.Sleep(30000);
			}
			num2++;
		}
	}

	public void UpdateRefactoringTaskBatchServer(int batchId, string serverName)
	{
		LogTrivialCall("UpdateRefactoringTaskBatchServer", batchId, serverName);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateRefactoringTaskBatchServer");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@BatchID", SqlDbType.Int).Value = batchId;
		sqlCommand.Parameters.Add("@ServerName", SqlDbType.NVarChar).Value = serverName;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		int num2 = num;
		if (num2 == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskBatchId), new object[1] { batchId.ToString() });
			throw new KeyNotFoundException(message);
		}
	}

	public void ReportRefactoringTaskBatchError(int batchId, string errorMessage)
	{
		LogTrivialCall("ReportRefactoringTaskBatchError", batchId, errorMessage);
		if (errorMessage.Length > 1024)
		{
			errorMessage = errorMessage.Substring(0, 1024);
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_ReportRefactoringTaskBatchError");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@BatchID", SqlDbType.Int).Value = batchId;
		sqlCommand.Parameters.Add("@ErrorDescription", SqlDbType.NVarChar).Value = errorMessage;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		int num2 = num;
		if (num2 == 1)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidRefactoringTaskBatchId), new object[1] { batchId.ToString() });
			throw new KeyNotFoundException(message);
		}
	}

	private RefactoringTaskBatchInfo ReadRefactoringTaskBatch(SqlDataReader reader)
	{
		RefactoringTaskBatchInfo refactoringTaskBatchInfo = new RefactoringTaskBatchInfo();
		refactoringTaskBatchInfo.id = (int)reader["BatchID"];
		refactoringTaskBatchInfo.taskId = (int)reader["TaskID"];
		refactoringTaskBatchInfo.startDocId = (long)reader["StartDocID"];
		refactoringTaskBatchInfo.endDocId = (long)reader["EndDocID"];
		refactoringTaskBatchInfo.numOfDocs = (int)reader["NumOfDocs"];
		refactoringTaskBatchInfo.serverName = (string)reader["ServerName"];
		refactoringTaskBatchInfo.assignedTime = (DateTime)reader["AssignedTime"];
		refactoringTaskBatchInfo.state = (RefactoringTaskBatchState)(short)reader["State"];
		object obj = reader["StartedTime"];
		if (obj != DBNull.Value)
		{
			refactoringTaskBatchInfo.startedTime = (DateTime)obj;
		}
		object obj2 = reader["HeartbeatTime"];
		if (obj2 != DBNull.Value)
		{
			refactoringTaskBatchInfo.heartbeatTime = (DateTime)obj2;
		}
		object obj3 = reader["FinishedTime"];
		if (obj3 != DBNull.Value)
		{
			refactoringTaskBatchInfo.finishedTime = (DateTime)obj3;
		}
		object obj4 = reader["LastErrorDescription"];
		if (obj4 != DBNull.Value)
		{
			refactoringTaskBatchInfo.lastErrorDescription = (string)obj4;
		}
		object obj5 = reader["LastErrorTime"];
		if (obj5 != DBNull.Value)
		{
			refactoringTaskBatchInfo.lastErrorTime = (DateTime)obj5;
		}
		refactoringTaskBatchInfo.errorCount = (int)reader["ErrorCount"];
		return refactoringTaskBatchInfo;
	}

	internal string[] ListKnownLotusNotesDatabases(string serverName)
	{
		NotesWebApplicationProxy lotusProxy = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetLotusProxy();
		if (null == lotusProxy)
		{
			ULS.SendTraceTag(1684697398u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Notes Web Service Application Proxy could not be found.");
			throw new ApplicationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorApplicationProxyNotFound));
		}
		DATABASEITEMID[] array = null;
		try
		{
			array = lotusProxy.EnumerateDatabases(serverName, "");
		}
		catch
		{
			ULS.SendTraceTag(1684697399u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "List of databases could not be retrieved from the Notes server {0}", serverName);
			return null;
		}
		string[] array2 = new string[array.Length];
		for (int i = 0; i < array.Length; i++)
		{
			array2[i] = array[i].databaseId;
		}
		return array2;
	}

	internal bool ExecuteQueryWrapper(SqlCommand command, bool canWait)
	{
		while (true)
		{
			for (int i = 0; i < 3; i++)
			{
				try
				{
					SearchAdminDatabase.ExecuteNonQuery(command);
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(1702179688u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "HandleException: Ignoring {0}-th  SqlException while trying to set status change request; sleeping for 5 sec before the next attempt;exception. {1}", i + 1, ex.ToString());
					Thread.Sleep(5000);
					continue;
				}
				break;
			}
			if ((int)command.Parameters["@ReturnValue"].Value != 1)
			{
				break;
			}
			if (!canWait)
			{
				return false;
			}
			Thread.Sleep(30000);
		}
		return true;
	}

	internal bool IsStatusChangeComplete(bool checkIfResetDone, bool checkIfPauseDone, bool checkIfResumeDone)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CheckIfStatusChangeComplete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CheckIfResetDone", SqlDbType.Int).Value = (checkIfResetDone ? 1 : 0);
		sqlCommand.Parameters.Add("@CheckIfPauseDone", SqlDbType.Int).Value = (checkIfPauseDone ? 1 : 0);
		sqlCommand.Parameters.Add("@CheckIfResumeDone", SqlDbType.Int).Value = (checkIfResumeDone ? 1 : 0);
		sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = 0;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
		{
			return true;
		}
		return false;
	}

	internal bool IsResumeComplete(int reason)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_CheckIfStatusChangeComplete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@CheckIfResetDone", SqlDbType.Int).Value = 0;
		sqlCommand.Parameters.Add("@CheckIfPauseDone", SqlDbType.Int).Value = 0;
		sqlCommand.Parameters.Add("@CheckIfResumeDone", SqlDbType.Int).Value = 1;
		sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = reason;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
		{
			return true;
		}
		return false;
	}

	internal bool SetStatusChangeRequest(bool haveResetRequest, bool havePauseRequest, int reason, bool canWait)
	{
		LogMajorCall("SetStatusChangeRequest (reset, pause, resume)", haveResetRequest, havePauseRequest, reason);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetStatusChangeRequest");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@HaveResetRequest", SqlDbType.Int).Value = (haveResetRequest ? 1 : 0);
		sqlCommand.Parameters.Add("@HavePauseRequest", SqlDbType.Int).Value = (havePauseRequest ? 1 : 0);
		sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = reason;
		return ExecuteQueryWrapper(sqlCommand, canWait);
	}

	internal bool SetRequestToPauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason, bool canWait)
	{
		return SetStatusChangeRequest(haveResetRequest: false, havePauseRequest: true, (int)reason, canWait);
	}

	internal bool IsSystemPausedForRefactoring(int refactoringPauseReason)
	{
		if ((refactoringPauseReason & 0x60) == 0)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Invalid refactoringPauseReason: {0}", new object[1] { refactoringPauseReason }));
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IsSystemPausedForRefactoring");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = refactoringPauseReason;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
		{
			return true;
		}
		return false;
	}

	internal void PauseForRefactoring()
	{
		if (!IsSystemPausedForRefactoring(32))
		{
			PauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_REFACTORING);
			RefreshAdminServer();
		}
	}

	internal void PauseForLinkRefactoring()
	{
		if (!IsSystemPausedForRefactoring(64))
		{
			PauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPS_PAUSE_FOR_LINK_REFACTORING);
			RefreshAdminServer();
		}
	}

	internal void PauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason)
	{
		if (!SetRequestToPauseSearchApplication(reason, canWait: true))
		{
			throw new Exception(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ApplicationPauseFailedExceptionMessage));
		}
		Microsoft.Office.Server.Search.Administration.CatalogPauseTimeout catalogPauseTimeout = new Microsoft.Office.Server.Search.Administration.CatalogPauseTimeout(TimeSpan.FromSeconds(3600.0));
		catalogPauseTimeout.Start();
		while (!IsSearchApplicationPaused())
		{
			catalogPauseTimeout.WaitAndThrowIfTimeout();
		}
	}

	internal bool ResumeSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason reason, SearchServiceApplication app)
	{
		if (!SetRequestToResumeSearchApplication((int)reason, canWait: true))
		{
			return false;
		}
		DateTime dateTime = DateTime.UtcNow + TimeSpan.FromMinutes(90.0);
		DateTime dateTime2 = DateTime.UtcNow + TimeSpan.FromMinutes(10.0);
		bool flag = false;
		while (!flag)
		{
			flag = IsSearchApplicationResumed((int)reason);
			if (flag)
			{
				break;
			}
			if (DateTime.UtcNow > dateTime2 && app.HasPotentiallyUnrespondingComponents())
			{
				return false;
			}
			if (DateTime.UtcNow > dateTime)
			{
				return false;
			}
			Thread.Sleep(10000);
		}
		return true;
	}

	internal bool IsSearchApplicationPaused()
	{
		return IsStatusChangeComplete(checkIfResetDone: false, checkIfPauseDone: true, checkIfResumeDone: false);
	}

	internal virtual int GetPauseCrawlsReasons()
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetPauseCrawlsReasons");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@ReturnValue"].Value;
	}

	internal bool SetRequestToResumeSearchApplication(int reasons, bool canWait)
	{
		return SetStatusChangeRequest(haveResetRequest: false, havePauseRequest: false, ~reasons, canWait);
	}

	internal void SetRequestToResumeSearchApplication()
	{
		SetStatusChangeRequest(haveResetRequest: false, havePauseRequest: false, 0, canWait: true);
	}

	internal bool IsSearchApplicationResumed(int reasons)
	{
		return IsResumeComplete(reasons);
	}

	internal bool IsSearchApplicationResumed()
	{
		return IsResumeComplete(int.MaxValue);
	}

	internal bool SetIndexStatusChangeRequest(bool haveResetRequest, bool havePauseRequest, bool haveResumeRequest, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reason)
	{
		ULS.SendTraceTag(2115741u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting index status change request (reset={0}, pause={1}, resume={2}, level={3}, reason={4})", haveResetRequest, havePauseRequest, haveResumeRequest, level, reason);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetIndexStatusChangeRequest");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@HaveResetRequest", SqlDbType.Int).Value = (haveResetRequest ? 1 : 0);
		sqlCommand.Parameters.Add("@HavePauseRequest", SqlDbType.Int).Value = (havePauseRequest ? 1 : 0);
		sqlCommand.Parameters.Add("@HaveResumeRequest", SqlDbType.Int).Value = (haveResumeRequest ? 1 : 0);
		sqlCommand.Parameters.Add("@Level", SqlDbType.Int).Value = level;
		sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = reason;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		ULS.SendTraceTag(2115742u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Return value after request is ={0}", num);
		return num == 0;
	}

	internal bool IsIndexResetCompleted()
	{
		ULS.SendTraceTag(2115743u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Checking whether index reset request is completed.");
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IndexIsResetCompleted");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@IsReset", SqlDbType.Int).Direction = ParameterDirection.Output;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Giving up executing SQL query vith return value {0}.", new object[1] { num }));
		}
		return (int)sqlCommand.Parameters["@IsReset"].Value == 1;
	}

	internal virtual bool IsIndexPauseCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reasons)
	{
		ULS.SendTraceTag(2115744u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Checking whether index pause request is completed with level = {0} and reason = {1}.", level, reasons);
		return IsPauseResumeCompleted(level, reasons, pause: true);
	}

	internal bool IsIndexResumeCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reasons)
	{
		ULS.SendTraceTag(2115745u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Checking whether index has been resumed with level = {0} and reason = {1}.", level, reasons);
		return IsPauseResumeCompleted(level, reasons, pause: false);
	}

	private bool IsPauseResumeCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel level, int reasons, bool pause)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IndexIsPauseCompleted");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@PauseLevel", SqlDbType.Int).Value = level;
		sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = reasons;
		sqlCommand.Parameters.Add("@CheckPause", SqlDbType.Int).Value = (pause ? 1 : 0);
		sqlCommand.Parameters.Add("@IsCompleted", SqlDbType.Int).Direction = ParameterDirection.Output;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Giving up executing SQL query with return value {0}.", new object[1] { num }));
		}
		return (int)sqlCommand.Parameters["@IsCompleted"].Value == 1;
	}

	internal virtual IndexStatusChangeRequest GetIndexStatusChangeRequest()
	{
		ULS.SendTraceTag(2115746u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The synchronizer is looking for a task to do on the index.");
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetIndexStatusChangeRequest");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@HaveResetRequest", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@HavePauseRequest", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@HaveResumeRequest", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@HaveMaintainSnapshotsRequest", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@HaveReleaseSnapshotsRequest", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@PauseSuccessfullyApplied", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@MaintainSnapshotsSuccessfullyApplied", SqlDbType.Int).Direction = ParameterDirection.Output;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Giving up executing SQL query with return value {0}.", new object[1] { num }));
		}
		IndexStatusChangeRequest result = default(IndexStatusChangeRequest);
		result.maintainSnapshotsVal = (int)sqlCommand.Parameters["@MaintainSnapshotsSuccessfullyApplied"].Value;
		result.pauseVal = (int)sqlCommand.Parameters["@PauseSuccessfullyApplied"].Value;
		result.updateMaintainSnapshots = false;
		result.updatePause = false;
		int num2 = (int)sqlCommand.Parameters["@HavePauseRequest"].Value;
		int num3 = (int)sqlCommand.Parameters["@HaveResumeRequest"].Value;
		if (num2 > 0)
		{
			result.pauseVal = num2;
			result.updatePause = true;
		}
		else if (num3 > 0)
		{
			result.pauseVal = 0;
			result.updatePause = true;
		}
		int num4 = (int)sqlCommand.Parameters["@HaveMaintainSnapshotsRequest"].Value;
		int num5 = (int)sqlCommand.Parameters["@HaveReleaseSnapshotsRequest"].Value;
		if (num4 > 0)
		{
			result.maintainSnapshotsVal = num4;
			result.updateMaintainSnapshots = true;
		}
		else if (num5 > 0)
		{
			result.maintainSnapshotsVal = 0;
			result.updateMaintainSnapshots = true;
		}
		result.resetIndex = (int)sqlCommand.Parameters["@HaveResetRequest"].Value == 1;
		return result;
	}

	internal virtual void IndexResetRequestCompleted()
	{
		ULS.SendTraceTag(2212319u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The application of an index reset request is being registered in the admin db.");
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IndexResetChangeRequestCompleted");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException($"Error updating database after index reset with return value {num}. Probably due to concurrent modification?");
		}
	}

	internal virtual void IndexPauseChangeRequestApplied(int maintainSnapshotsReasons, int pauseReasons)
	{
		ULS.SendTraceTag(2115747u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "The application of a pause change request is being registered in the admin db with pausereasons {0} and maintainSnapshotsReasons {1}.", pauseReasons, maintainSnapshotsReasons);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IndexPauseChangeRequestApplied");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@PauseReasons", SqlDbType.Int).Value = pauseReasons;
		sqlCommand.Parameters.Add("@MaintainSnapshotsReasons", SqlDbType.Int).Value = maintainSnapshotsReasons;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException($"Error updating database after pause with return value {num} Probably due to concurrent modification?");
		}
	}

	internal virtual IsPausingCompletionExpected IndexIsPauseCompletionExpected()
	{
		ULS.SendTraceTag(2115776u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Checking whether pause completion is expected.");
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IndexIsPauseCompletionExpected");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@IsPauseCompletionExpected", SqlDbType.Int).Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add("@IsMaintainSnapshotsCompletionExpected", SqlDbType.Int).Direction = ParameterDirection.Output;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Error accessing database with return value {0}.", new object[1] { num }));
		}
		int num2 = (int)sqlCommand.Parameters["@IsMaintainSnapshotsCompletionExpected"].Value;
		IsPausingCompletionExpected result = default(IsPausingCompletionExpected);
		result.isMaintainSnapshotsCompletionExpected = num2 != -1;
		result.isMaintainSnapshoting = num2 != 0;
		int num3 = (int)sqlCommand.Parameters["@IsPauseCompletionExpected"].Value;
		result.isPauseCompletionExpected = num3 != -1;
		result.isPausing = num3 != 0;
		result.currentPauseReasons = num3;
		return result;
	}

	internal void IndexPauseChangeRequestCompleted(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseLevel pauseLevel)
	{
		ULS.SendTraceTag(2115777u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting pause request completed for pause level {0}.", pauseLevel);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_IndexPauseChangeRequestCompleted");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@PauseLevel", SqlDbType.Int).Value = (int)pauseLevel;
		int num = ExecuteAdminDBQuery(sqlCommand, 3, 5000, "@ReturnValue");
		if (num != 0)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Error updating database after pause with return value {0}.", new object[1] { num }));
		}
	}

	private int ExecuteAdminDBQuery(SqlCommand command, int numRetries, int sleepMillis, string returnValueName = null)
	{
		for (int i = 0; i < numRetries; i++)
		{
			try
			{
				int result = SearchAdminDatabase.ExecuteNonQuery(command);
				if (returnValueName == null)
				{
					return result;
				}
				return (int)command.Parameters[returnValueName].Value;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(2115778u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "HandleException: Ignoring {0}-th  SqlException while trying to set status change request; sleeping for 5 sec before the next attempt;exception. {1}", i + 1, ex.ToString());
				Thread.Sleep(sleepMillis);
			}
		}
		return 1;
	}

	internal bool SetRequestResetSearchApplication(bool canWait)
	{
		return SetStatusChangeRequest(haveResetRequest: true, havePauseRequest: false, 0, canWait);
	}

	internal bool IsSearchApplicationResetCompleted()
	{
		return IsStatusChangeComplete(checkIfResetDone: true, checkIfPauseDone: false, checkIfResumeDone: false);
	}

	internal void UpdateConfigurationAfterRestore(string newName)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateConfigurationAfterRestore");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@OldApplicationName", SqlDbType.NVarChar, 300).Value = DBNull.Value;
		sqlCommand.Parameters.Add("@NewApplicationName", SqlDbType.NVarChar, 300).Value = newName;
		SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
	}

	internal void UpdateAfterConfigRestore(Guid csGuid, string csName, Guid arsGuid, string arsName, Guid lnkGuid, string lnkName, bool o15AdminDbBuildVersion, out Guid ccGuid)
	{
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateAfterConfigRestore"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@CrawlStoreID", SqlDbType.UniqueIdentifier).Value = csGuid;
			sqlCommand.Parameters.Add("@CrawlStoreName", SqlDbType.NVarChar).Value = csName;
			if (o15AdminDbBuildVersion)
			{
				sqlCommand.Parameters.Add("@AnalyticsReportingStoreID", SqlDbType.UniqueIdentifier).Value = arsGuid;
				sqlCommand.Parameters.Add("@AnalyticsReportingStoreName", SqlDbType.NVarChar).Value = arsName;
				sqlCommand.Parameters.Add("@LinkStoreID", SqlDbType.UniqueIdentifier).Value = lnkGuid;
				sqlCommand.Parameters.Add("@LinkStoreName", SqlDbType.NVarChar).Value = lnkName;
			}
			else
			{
				sqlCommand.Parameters.Add("@PropertyStoreID", SqlDbType.UniqueIdentifier).Value = Guid.Empty;
				sqlCommand.Parameters.Add("@PropertyStoreName", SqlDbType.NVarChar).Value = "NotUsedAnymore__ToBeDeleted";
				sqlCommand.Parameters.Add("@QueryComponentID", SqlDbType.UniqueIdentifier).Direction = ParameterDirection.Output;
			}
			sqlCommand.Parameters.Add("@CrawlComponentID", SqlDbType.UniqueIdentifier).Direction = ParameterDirection.Output;
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand);
			ccGuid = ((sqlCommand.Parameters["@CrawlComponentID"].Value != DBNull.Value) ? ((Guid)sqlCommand.Parameters["@CrawlComponentID"].Value) : Guid.Empty);
		}
		if (o15AdminDbBuildVersion)
		{
			string cmdText = "TRUNCATE TABLE dbo.MSSQLogPartitioning\r\n                    TRUNCATE TABLE dbo.MSSSearchAnalyticsPartitioning";
			using SqlCommand sqlCommand2 = new SqlCommand(cmdText);
			sqlCommand2.CommandType = CommandType.Text;
			SearchAdminDatabase.ExecuteNonQuery(sqlCommand2);
		}
	}

	internal long ValidateApplicationPath(string location, long minimumFreeDiskSpace)
	{
		return RunOnServer(delegate
		{
			Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance value = server.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance>();
			if (value == null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchDataAccessServiceInstanceDoesNotExist), new object[1] { server.Name }));
			}
			return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateApplicationPath(value.AvailableFreeSpacePerDrive, location, minimumFreeDiskSpace);
		}, () => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateApplicationPath(location, minimumFreeDiskSpace));
	}

	private void ClearProjectInterfaces()
	{
		admin = null;
		apps = null;
		app = null;
		project = null;
	}

	private Exception HandleException(Exception ex)
	{
		Exception ex2 = ex;
		try
		{
			if (ex2.InnerException != null)
			{
				ex2 = ex2.InnerException;
			}
			ex = ((!(ex2 is COMException ex3)) ? ((!(ex2 is KeyNotFoundException ex4)) ? ex2 : new DeletedConcurrencyException(ex4.Message, ex4)) : ((ex3.ErrorCode == -2147217991) ? new UpdatedConcurrencyException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.UpdatedConcurrencyExceptionMessage), ex3) : ((ex3.ErrorCode == -2147217990) ? new DatabaseException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PersistingStateExceptionMessage), ex3) : ((ex3.ErrorCode != -1073475027) ? ex2 : new DatabaseException(ex3.Message, ex3)))));
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(1684697649u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "HandleException: Ignoring exception; rethrowing original exception. {0}", ex5.ToString());
		}
		return ex;
	}

	private int WriteAndReturnVersion(CodeToRun<int> remoteCode, VoidCodeToRun localCode, int versionIn)
	{
		if (remoteCode == null)
		{
			throw new ArgumentNullException("remoteCode");
		}
		if (localCode == null)
		{
			throw new ArgumentNullException("localCode");
		}
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		Microsoft.Office.Server.Security.SecurityContext securityContext = null;
		try
		{
			if (SPServer.Local == server)
			{
				WindowsPrincipal windowsPrincipal = new WindowsPrincipal(WindowsIdentity.GetCurrent());
				if (!windowsPrincipal.IsInRole(WindowsBuiltInRole.Administrator))
				{
					securityContext = Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
				}
				ClearProjectInterfaces();
				int plVersionOut = versionIn;
				if (App != null && App.IsMounted)
				{
					App.ValidateVersionForWrite(versionIn, out plVersionOut);
					versionStamp = plVersionOut;
				}
				localCode();
				ClearProjectInterfaces();
				return plVersionOut;
			}
			securityContext = Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
			versionStamp = remoteCode();
			return versionStamp;
		}
		catch (Exception ex)
		{
			throw HandleException(ex);
		}
		finally
		{
			if (securityContext != null)
			{
				securityContext.Dispose();
				securityContext = null;
			}
		}
	}

	private T RunOnServer<T>(CodeToRun<T> remoteCode, CodeToRun<T> localCode)
	{
		return RunOnServer(remoteCode, localCode, useCurrentSecurityContext: false, -1);
	}

	private T RunOnServer<T>(CodeToRun<T> remoteCode, CodeToRun<T> localCode, int versionIn)
	{
		return RunOnServer(remoteCode, localCode, useCurrentSecurityContext: false, versionIn);
	}

	private T RunOnServer<T>(CodeToRun<T> remoteCode, CodeToRun<T> localCode, bool useCurrentSecurityContext, int versionIn)
	{
		if (remoteCode == null)
		{
			throw new ArgumentNullException("remoteCode");
		}
		if (localCode == null)
		{
			throw new ArgumentNullException("localCode");
		}
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		Microsoft.Office.Server.Security.SecurityContext securityContext = null;
		try
		{
			if (SPServer.Local == server)
			{
				if (!useCurrentSecurityContext)
				{
					WindowsPrincipal windowsPrincipal = new WindowsPrincipal(WindowsIdentity.GetCurrent());
					if (!windowsPrincipal.IsInRole(WindowsBuiltInRole.Administrator))
					{
						securityContext = Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
					}
				}
				ClearProjectInterfaces();
				if (versionIn >= 0 && App != null && App.IsMounted)
				{
					App.ValidateVersionForRead(versionIn);
				}
				return localCode();
			}
			if (!useCurrentSecurityContext)
			{
				securityContext = Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
			}
			return remoteCode();
		}
		catch (Exception ex)
		{
			throw HandleException(ex);
		}
		finally
		{
			if (securityContext != null)
			{
				securityContext.Dispose();
				securityContext = null;
			}
		}
	}

	private void RunVoidOnServer(VoidCodeToRun remoteCode, VoidCodeToRun localCode)
	{
		RunVoidOnServer(remoteCode, localCode, useCurrentSecurityContext: false, -1);
	}

	private void RunVoidOnServer(VoidCodeToRun remoteCode, VoidCodeToRun localCode, int versionIn)
	{
		RunVoidOnServer(remoteCode, localCode, useCurrentSecurityContext: false, -1);
	}

	private void RunVoidOnServer(VoidCodeToRun remoteCode, VoidCodeToRun localCode, bool useCurrentSecurityContext, int versionIn)
	{
		if (remoteCode == null)
		{
			throw new ArgumentNullException("remoteCode");
		}
		if (localCode == null)
		{
			throw new ArgumentNullException("localCode");
		}
		Microsoft.Office.Server.Security.SecurityContext securityContext = null;
		try
		{
			if (SPServer.Local == server)
			{
				if (!useCurrentSecurityContext)
				{
					WindowsPrincipal windowsPrincipal = new WindowsPrincipal(WindowsIdentity.GetCurrent());
					if (!windowsPrincipal.IsInRole(WindowsBuiltInRole.Administrator))
					{
						securityContext = Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
					}
				}
				ClearProjectInterfaces();
				if (versionIn >= 0 && App != null && App.IsMounted)
				{
					App.ValidateVersionForRead(versionIn);
				}
				localCode();
			}
			else
			{
				if (!useCurrentSecurityContext)
				{
					securityContext = Microsoft.Office.Server.Security.SecurityContext.RevertToSelf();
				}
				remoteCode();
			}
		}
		catch (Exception ex)
		{
			throw HandleException(ex);
		}
		finally
		{
			if (securityContext != null)
			{
				securityContext.Dispose();
				securityContext = null;
			}
		}
	}

	private static Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal[] GetStartAddressesData(IContentSource cs)
	{
		List<Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal> list = new List<Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal>();
		foreach (IStartAddress startAddress in cs.StartAddresses)
		{
			Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal startAddressInternal = new Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal();
			startAddressInternal.uri = startAddress.URL;
			Microsoft.Office.Server.Search.Internal.Administration.StartAddressInternal startAddressInternal2 = startAddressInternal;
			startAddress.GetCrawlTarget(out startAddressInternal2.crawlTarget, out var pfUseSSLWithCT, out var pfUseCTForIntranet);
			startAddressInternal2.useSSLWithCT = pfUseSSLWithCT != 0;
			startAddressInternal2.useCTForIntranet = pfUseCTForIntranet != 0;
			list.Add(startAddressInternal2);
		}
		return list.ToArray();
	}

	private Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal GetContentSourceData(IContentSource cs, IGatherProjectAdmin Project)
	{
		if (Project == null)
		{
			throw new ArgumentNullException("Project");
		}
		if (cs == null)
		{
			throw new ArgumentNullException("cs");
		}
		Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal contentSourceInternal = new Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal();
		contentSourceInternal.id = (int)cs.ContentSourceID;
		contentSourceInternal.systemCreated = cs.ReadOnly;
		contentSourceInternal.type = cs.ContentSourceType;
		contentSourceInternal.name = cs.ContentSourceName;
		contentSourceInternal.metadata = cs.Metadata;
		contentSourceInternal.followDirectories = cs.FollowDirectories;
		contentSourceInternal.pageDepth = ((cs.EnumerationDepth == -1) ? int.MaxValue : cs.EnumerationDepth);
		contentSourceInternal.siteDepth = ((cs.HostDepth == -1) ? int.MaxValue : cs.HostDepth);
		contentSourceInternal.wssCrawlStyle = (SharePointCrawlBehavior)cs.WssCrawlStyle;
		contentSourceInternal.crawlPriority = cs.CrawlPriority;
		contentSourceInternal.refreshCrawls = cs.RefreshCrawls;
		contentSourceInternal.enableContinuousCrawls = cs.EnableContinuousCrawls;
		contentSourceInternal.fullCrawlTrigger = cs.FullCrawlTrigger as byte[];
		contentSourceInternal.incCrawlTrigger = cs.IncCrawlTrigger as byte[];
		contentSourceInternal.startAddresses = GetStartAddressesData(cs);
		contentSourceInternal.fullScheduleDescription = null;
		contentSourceInternal.nextFullCrawlStart = DateTime.MaxValue;
		contentSourceInternal.incScheduleDescription = null;
		contentSourceInternal.nextIncCrawlStart = DateTime.MaxValue;
		if (contentSourceInternal.fullCrawlTrigger != null)
		{
			try
			{
				Project.Gather.ContentSources.ValidateTrigger(contentSourceInternal.fullCrawlTrigger, out contentSourceInternal.fullScheduleDescription, out contentSourceInternal.nextFullCrawlStart);
			}
			catch (COMException ex)
			{
				ULS.SendTraceTag(1684697650u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to validate Content Source full crawl trigger and get its description and next scheduled crawl. {0}", ex.ToString());
				if (ex.ErrorCode != -2147024891)
				{
					throw;
				}
				ULS.SendTraceTag(1684697651u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Full crawl trigger: Ignoring previous exception. The schedule description and its next full crawl time are not available.");
			}
		}
		if (contentSourceInternal.incCrawlTrigger != null)
		{
			try
			{
				Project.Gather.ContentSources.ValidateTrigger(contentSourceInternal.incCrawlTrigger, out contentSourceInternal.incScheduleDescription, out contentSourceInternal.nextIncCrawlStart);
			}
			catch (COMException ex2)
			{
				ULS.SendTraceTag(1684697652u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to validate Content Source incremental crawl trigger and get its description and next scheduled crawl. {0}", ex2.ToString());
				if (ex2.ErrorCode != -2147024891)
				{
					throw;
				}
				ULS.SendTraceTag(1684697653u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Incremental crawl trigger: Ignoring previous exception. The schedule description and its next full crawl time are not available.");
			}
		}
		contentSourceInternal.dynamic.crawlStatus = cs.Status;
		contentSourceInternal.dynamic.crawlStarted = cs.CrawlStarted;
		contentSourceInternal.dynamic.crawlCompleted = cs.CrawlCompleted;
		contentSourceInternal.dynamic.deleteCount = cs.CrawlDeletes;
		contentSourceInternal.dynamic.errorCount = cs.CrawlErrors;
		contentSourceInternal.dynamic.levelHighErrorCount = cs.CrawlLevelHighErrors;
		contentSourceInternal.dynamic.levelImportantRecurringErrorCount = cs.CrawlLevelImportantRecurringErrors;
		contentSourceInternal.dynamic.levelHighRecurringErrorCount = cs.CrawlLevelHighRecurringErrors;
		contentSourceInternal.dynamic.levelHighTotalCount = cs.CrawlLevelHighTotalCount;
		contentSourceInternal.dynamic.levelImportantTotalCount = cs.CrawlLevelImportantTotalCount;
		contentSourceInternal.dynamic.successCount = cs.CrawlSuccesses;
		contentSourceInternal.dynamic.warningCount = cs.CrawlWarnings;
		contentSourceInternal.dynamic.continuousCrawlStatus = cs.ContinuousCrawlStatus;
		return contentSourceInternal;
	}

	internal virtual void CleanSiteAndPathRule(Uri uriToRemove)
	{
		if (IsPeopleScheme(uriToRemove.Scheme))
		{
			return;
		}
		string authority = uriToRemove.Authority;
		if (Project.Gather.Sites[authority] != null)
		{
			string text = uriToRemove.ToString().TrimEnd('/');
			if (Project.Gather.Sites[authority].Paths[text] != null)
			{
				Project.Gather.Sites[authority].Paths.Remove(text);
			}
			text = uriToRemove.Scheme + Uri.SchemeDelimiter + uriToRemove.Authority + "/*";
			if (Project.Gather.Sites[authority].Paths.Count == 1 && Project.Gather.Sites[authority].Paths[text] != null)
			{
				ULS.SendTraceTag(1684697656u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': Removing path rule '{1}' from site rule container '{2}'. Current path rule count is '{3}'.", applicationName, text, authority, Project.Gather.Sites[authority].Paths.Count.ToString(CultureInfo.InvariantCulture));
				Project.Gather.Sites[authority].Paths.Remove(text);
			}
			if (Project.Gather.Sites[authority].Paths.Count == 0)
			{
				ULS.SendTraceTag(1684697657u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': Removing site rule container '{1}'", applicationName, authority);
				Project.Gather.Sites.Remove(authority);
			}
		}
	}

	internal bool IsPeopleScheme(string scheme)
	{
		bool result = false;
		if (scheme.Equals("sps3", StringComparison.OrdinalIgnoreCase) || scheme.Equals("sps4", StringComparison.OrdinalIgnoreCase) || scheme.Equals("sps3s", StringComparison.OrdinalIgnoreCase) || scheme.Equals("sps4s", StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}

	internal virtual void AddSiteAndPathRule(Uri uriToAdd)
	{
		if (!IsPeopleScheme(uriToAdd.Scheme))
		{
			string authority = uriToAdd.Authority;
			ISiteRestriction siteRestriction = Project.Gather.Sites[authority];
			if (siteRestriction == null)
			{
				ULS.SendTraceTag(1684697904u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': Adding site rule container '{1}'.", applicationName, authority);
				siteRestriction = Project.Gather.Sites.Add(authority, fIncluded: true);
			}
			string text = uriToAdd.Scheme + Uri.SchemeDelimiter + uriToAdd.Authority;
			text += "/*";
			if (siteRestriction.Paths[text] == null)
			{
				ULS.SendTraceTag(1684697905u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Application '{0}': Adding inclusive site path rule '{1}' for site rule container '{2}'.", applicationName, text, authority);
				ISitePath2 sitePath = (ISitePath2)siteRestriction.Paths.Add(text, fIncluded: true);
				sitePath.ContentClass = "urn:content-class:remotesite";
			}
			text = uriToAdd.ToString().TrimEnd('/');
			if (siteRestriction.Paths[text] == null)
			{
				siteRestriction.Paths.Add(text, fIncluded: true);
			}
		}
	}

	internal static string GetCurrentUserForAudit()
	{
		if (HttpContext.Current != null)
		{
			return HttpContext.Current.User.Identity.Name;
		}
		if (WindowsIdentity.GetCurrent(ifImpersonating: true) != null)
		{
			return WindowsIdentity.GetCurrent(ifImpersonating: true).Name;
		}
		if (WindowsIdentity.GetCurrent(ifImpersonating: false) != null)
		{
			return WindowsIdentity.GetCurrent(ifImpersonating: false).Name;
		}
		return string.Empty;
	}

	private static IContentSource getContentSource(IGatherProjectAdmin objGatherProject, string contentSourceName)
	{
		foreach (IContentSource contentSource in objGatherProject.Gather.ContentSources)
		{
			if (contentSource.ContentSourceName == contentSourceName)
			{
				return contentSource;
			}
		}
		return null;
	}

	private void StartCrawl(string contentSourceName, int type)
	{
		IContentSource contentSource = getContentSource(Project, contentSourceName);
		contentSource.StartCrawl(type);
	}

	private void RefreshAdminServer()
	{
		if (mode == Mode.Admin)
		{
			SPServer sPServer = application.AdminComponent.Server.Server;
			if (server != sPServer)
			{
				ULS.SendTraceTag(1731422328u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "adjusting server value because the admin server for application {0} has changed from {1} to {2}", application.DisplayName, server.Name, sPServer.Name);
				server = sPServer;
			}
		}
	}

	private void LogMajorCall(string methodName, params object[] arguments)
	{
		LogCall(LogLevel.Major, methodName, arguments);
	}

	private void LogCall(string methodName, params object[] arguments)
	{
		LogCall(LogLevel.Regular, methodName, arguments);
	}

	private void LogTrivialCall(string methodName, params object[] arguments)
	{
		LogCall(LogLevel.Trivial, methodName, arguments);
	}

	private void LogCall(LogLevel level, string methodName, params object[] arguments)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("executing ");
		stringBuilder.Append(methodName);
		stringBuilder.Append('(');
		bool flag = true;
		foreach (object obj in arguments)
		{
			if (!flag)
			{
				stringBuilder.Append(", ");
			}
			stringBuilder.Append((obj == null) ? "null" : obj.ToString());
			flag = false;
		}
		stringBuilder.Append(')');
		Log(level, stringBuilder.ToString());
	}

	private void LogError(string formatString, params object[] arguments)
	{
		Log(LogLevel.Error, formatString, arguments);
	}

	private void LogMajor(string formatString, params object[] arguments)
	{
		Log(LogLevel.Major, formatString, arguments);
	}

	private void Log(string formatString, params object[] arguments)
	{
		Log(LogLevel.Regular, formatString, arguments);
	}

	private void LogTrivial(string formatString, params object[] arguments)
	{
		Log(LogLevel.Trivial, formatString, arguments);
	}

	private void Log(LogLevel level, string formatString, params object[] arguments)
	{
		Log(level, string.Format(formatString, arguments));
	}

	private void Log(LogLevel level, string message)
	{
		if (mode != Mode.Native)
		{
			ULS.SendTraceTag(1684697906u, ULSCat.msoulscat_SEARCH_Admin, TranslateLevel(level), "{0}", LogPrefix + message);
		}
	}

	private bool GetShouldLog(LogLevel level)
	{
		if (mode != Mode.Native)
		{
			return ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, TranslateLevel(level));
		}
		return level < NativeLoggingLevel;
	}

	private static ULSTraceLevel TranslateLevel(LogLevel level)
	{
		return level switch
		{
			LogLevel.Error => ULSTraceLevel.Monitorable, 
			LogLevel.Major => ULSTraceLevel.High, 
			LogLevel.Regular => ULSTraceLevel.Medium, 
			LogLevel.Trivial => ULSTraceLevel.VerboseEx, 
			_ => ULSTraceLevel.Verbose, 
		};
	}

	private void AssertParameter(string parameterName, bool condition)
	{
		_ = mode;
		_ = 5;
		if (!condition)
		{
			LogError("invalid parameter {0}", parameterName);
			throw new ArgumentException(parameterName);
		}
	}
}
