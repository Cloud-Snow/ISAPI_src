using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Security.Permissions;
using System.ServiceProcess;
using System.Threading;
using Microsoft.SharePoint.AdministrationOperation;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an upgrade job definition.</summary>
[Guid("3144ED38-69E9-46ec-B89F-3037F8FFD1A8")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPUpgradeJobDefinition : SPAdministrationServiceJobDefinition
{
	private const int MaxUpdateFrequency = 15;

	private SPManager m_Manager;

	private SPUpgradeSession m_Session;

	private SPChronoMeter m_chronoMeterTotal;

	private SPChronoMeter m_chronoMeterRefresh;

	[Persisted]
	private SPRunningJobStatus m_status = SPRunningJobStatus.Initialized;

	[Persisted]
	private bool m_bIsRunning;

	[Persisted]
	private Mode m_mode;

	[Persisted]
	private bool m_skipSiteUpgrade;

	[Persisted]
	private SPPersistedObject m_Object;

	[Persisted]
	private Guid m_SessionId;

	[Persisted]
	private int m_ExecuteWaitInterval;

	[Persisted]
	private long m_dtStarted;

	private string m_strLogFilePath;

	internal SPManager Manager
	{
		get
		{
			if (m_Manager == null)
			{
				m_Manager = SPManager.Instance;
			}
			return m_Manager;
		}
	}

	internal SPUpgradeSession Session => m_Session;

	internal SPChronoMeter TotalChronoMeter
	{
		get
		{
			if (m_chronoMeterTotal == null)
			{
				m_chronoMeterTotal = new SPChronoMeter();
			}
			return m_chronoMeterTotal;
		}
	}

	internal SPChronoMeter RefreshChronoMeter
	{
		get
		{
			if (m_chronoMeterRefresh == null)
			{
				m_chronoMeterRefresh = new SPChronoMeter();
			}
			return m_chronoMeterRefresh;
		}
	}

	/// <summary>Gets a value indicating the current status of the upgrade job.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.SPRunningJobStatus" /> value.</returns>
	public new SPRunningJobStatus Status => m_status;

	/// <summary>Gets a <see cref="T:System.Boolean" /> value that indicates whether the job is currently executing.</summary>
	/// <returns>true if the job is executing; otherwise, false.</returns>
	public bool IsRunning => m_bIsRunning;

	/// <summary>Gets or sets a value that indicates the type of upgrade that the current job defines.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Upgrade.Mode" /> value.</returns>
	public Mode Mode
	{
		get
		{
			return m_mode;
		}
		set
		{
			m_mode = value;
		}
	}

	public bool SkipSiteUpgrade
	{
		get
		{
			return m_skipSiteUpgrade;
		}
		set
		{
			m_skipSiteUpgrade = value;
		}
	}

	/// <summary>Gets or sets the path for the log file on the local server.</summary>
	/// <returns>A <see cref="T:System.String" /> object containing a path.</returns>
	[Obsolete("SPWssUpgradeJobDefinition will use Session.LogFilePath instead")]
	public string LogFilePath
	{
		get
		{
			return m_strLogFilePath;
		}
		set
		{
			m_strLogFilePath = value;
		}
	}

	/// <summary>Gets a string indicating how long the job has taken so far.</summary>
	/// <returns>A <see cref="T:System.String" /> representation of a <see cref="T:System.TimeSpan" /> value.</returns>
	public string ElapsedTime
	{
		get
		{
			DateTime dateTime = DateTime.FromBinary(m_dtStarted);
			return (DateTime.Now - dateTime).ToString();
		}
	}

	internal int ExecuteWaitInterval
	{
		get
		{
			return m_ExecuteWaitInterval;
		}
		set
		{
			m_ExecuteWaitInterval = value;
		}
	}

	public override string Description => SPResource.GetString("UpgradeTimerJobDescription");

	public override string DisplayName => SPResource.GetString("UpgradeJobTitle");

	/// <summary>Gets or sets the object to be upgraded.</summary>
	/// <returns>An object of type <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" />.</returns>
	/// <exception cref="T:System.InvalidOperationException">The value of the <see cref="P:Microsoft.SharePoint.Administration.SPUpgradeJobDefinition.Mode" /> property specifies an upgrade mode that is not appropriate for this object.</exception>
	public SPPersistedObject Object
	{
		get
		{
			return m_Object;
		}
		set
		{
			if (Mode == Mode.InPlace)
			{
				if (!(value is IUpgradable))
				{
					throw new InvalidOperationException();
				}
				m_Object = value;
				return;
			}
			throw new InvalidOperationException();
		}
	}

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	public Guid SessionId
	{
		get
		{
			return m_SessionId;
		}
		set
		{
			m_SessionId = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPUpgradeJobDefinition" /> class.</summary>
	public SPUpgradeJobDefinition()
	{
	}

	[Obsolete("Use the simplified SPUpgradeJobDefinition constructor", false)]
	public SPUpgradeJobDefinition(string name, SPService service, SPServer server, SPJobLockType lockType)
		: this(name, service, server)
	{
	}

	public SPUpgradeJobDefinition(string name, SPService service, SPServer server)
		: base(name, service, server, SPJobLockType.None)
	{
	}

	internal static SPUpgradeJobDefinition Create()
	{
		return new SPUpgradeJobDefinition("job-upgrade", SPFarm.Local.TimerService, SPServer.Local);
	}

	internal void Initialize(SPUpgradeJobDefinition clone)
	{
		Initialize((SPPersistedObject)clone);
		base.Id = Guid.NewGuid();
		InvalidateRowVersion();
		ResetStatus();
	}

	private void ResetStatus()
	{
		m_status = SPRunningJobStatus.Initialized;
		m_bIsRunning = false;
	}

	/// <summary>Executes the job specified by the job definition.</summary>
	/// <param name="targetInstanceId">The value passed in this parameter is ignored. Pass a value of Guid.Empty</param>
	public override void Execute(Guid targetInstanceId)
	{
		if (m_ExecuteWaitInterval > 0)
		{
			Thread.Sleep(m_ExecuteWaitInterval * 1000);
		}
		bool flag = false;
		bool flag2 = false;
		m_bIsRunning = true;
		CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
		CultureInfo currentUICulture = Thread.CurrentThread.CurrentUICulture;
		if (Thread.CurrentThread.CurrentCulture.DisplayName != SPGlobalAdmin.ServerCulture.DisplayName)
		{
			Thread.CurrentThread.CurrentCulture = SPGlobalAdmin.ServerCulture;
		}
		if (Thread.CurrentThread.CurrentUICulture.DisplayName != SPGlobalAdmin.ServerCulture.DisplayName)
		{
			Thread.CurrentThread.CurrentUICulture = SPGlobalAdmin.ServerCulture;
		}
		try
		{
			m_dtStarted = DateTime.Now.ToBinary();
			Update();
			TotalChronoMeter.Start();
			RefreshChronoMeter.Start();
			Manager.Mode = Mode;
			if (m_Session == null && m_SessionId != Guid.Empty)
			{
				m_Session = SPManager.ContinueSessionOnLocalThread(m_SessionId, consoleOutput: false);
			}
			Session.ProgressUpdateEvent += ProgressUpdateEventHandlerMethod;
			flag2 = true;
			if (Mode == Mode.InPlace)
			{
				if (Object is IUpgradable o)
				{
					Manager.SkipSiteUpgrade = SkipSiteUpgrade;
					Session.MainUpgradeStartsNow(farmInplaceUpgrade: true);
					Session.Upgrade(o, bRecurse: true);
					SPServerProductInfo.UpdateProductInfoInDatabase(SPServer.Local.Id);
				}
				Manager.ClearUpgradeSetupTypeRegkey();
				Session.LogEnd();
				return;
			}
			throw new InvalidOperationException();
		}
		catch (Exception ex)
		{
			flag = true;
			Session.Log.ErrorTag(2467089u, string.Format(CultureInfo.InvariantCulture, "Upgrade Timer job is exiting due to exception: {0}", new object[1] { ex }));
			ULS.SendTraceTag(1668904247u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "Upgrade Timer job is exiting due to exception: {0}", ex);
			if (Mode == Mode.InPlace)
			{
				Manager.SetUpgradeTimerJobFailed(b: true);
			}
			throw;
		}
		finally
		{
			if (flag2)
			{
				Session.ProgressUpdateEvent -= ProgressUpdateEventHandlerMethod;
			}
			m_bIsRunning = false;
			_ = DateTime.MinValue;
			if (flag)
			{
				m_status = SPRunningJobStatus.Failed;
			}
			else
			{
				m_status = SPRunningJobStatus.Succeeded;
				_ = DateTime.UtcNow;
			}
			if (Session.ErrorCount > 0)
			{
				Manager.SetUpgradeTimerJobFailed(b: true);
			}
			Manager.RemoveUpgradeTimerJobRegKey(deleteJob: false);
			if (Session != null)
			{
				Session.FinishOnLocalThread();
			}
			Update();
			if (3 == SPAdvApi32.GetServiceStartupType(SPConstants.AdminServiceName) && SPAdvApi32.IsServiceRunning(SPConstants.AdminServiceName))
			{
				string text = "Turning off the administration service since upgrade " + ((m_status == SPRunningJobStatus.Succeeded) ? "is finished." : "has failed. Restart it before resuming upgrade.");
				ULS.SendTraceTag(959657575u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "{0}", text);
				Manager.Log.InfoTag(2467090u, string.Format(CultureInfo.InvariantCulture, text));
				try
				{
					SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
					administrationOperation.DoStopWindowsService(SPConstants.AdminServiceName);
				}
				catch (RemotingException)
				{
				}
				using (ServiceController serviceController = new ServiceController(SPConstants.AdminServiceName))
				{
					try
					{
						serviceController.WaitForStatus(ServiceControllerStatus.Stopped, new TimeSpan(0, 0, 30));
					}
					catch (System.ServiceProcess.TimeoutException)
					{
					}
				}
				if (SPAdvApi32.IsServiceRunning(SPConstants.AdminServiceName))
				{
					string text2 = "Error shutting down the administration service after upgrade. Service must be shut down manually.";
					ULS.SendTraceTag(959657576u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Monitorable, "{0}", text2);
					Manager.Log.ErrorTag(2467091u, string.Format(CultureInfo.InvariantCulture, text2));
				}
			}
			Thread.CurrentThread.CurrentCulture = currentCulture;
			Thread.CurrentThread.CurrentUICulture = currentUICulture;
		}
	}

	internal void ProgressUpdateEventHandlerMethod(object sender, SPProgressUpdateEventArgs args)
	{
		Update();
		int num = (int)args.Percentage;
		if (num > 100)
		{
			ULS.SendTraceTag(2487506u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "Upgrade timer job progress {0} > 100.", num);
			num = 100;
		}
		else if (num < 0)
		{
			ULS.SendTraceTag(2487507u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "Upgrade timer job progress {0} < 0.", num);
			num = 0;
		}
		UpdateProgress(num);
		RefreshChronoMeter.Start();
	}
}
