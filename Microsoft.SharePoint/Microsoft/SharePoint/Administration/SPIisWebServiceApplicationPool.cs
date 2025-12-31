using System;
using System.Globalization;
using System.Management.Automation;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Administration;

[Guid("F9338406-BA5D-456B-8502-E9E195DDC328")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPIisWebServiceApplicationPool : SPPersistedObject
{
	[Flags]
	internal enum SPIisWebServiceApplicationPoolOptions
	{
		None = 0,
		UseObjectNameAsIisObjectName = 1,
		RecycleDaily = 2
	}

	private const string DefaultSystemApplicationPoolName = "SharePoint Web Services System";

	private static readonly object s_SynchronizationLock = new object();

	[Persisted]
	private IdentityType m_IdentityType;

	[Persisted]
	private SPManagedAccount m_ManagedAccount;

	[Persisted]
	private SPIisWebServiceApplicationPoolOptions m_Options;

	private bool m_IdentityChanged;

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public new string Name => base.Name;

	internal string IisObjectName
	{
		get
		{
			string text = null;
			if ((SPIisWebServiceApplicationPoolOptions.UseObjectNameAsIisObjectName & m_Options) > SPIisWebServiceApplicationPoolOptions.None)
			{
				return Name;
			}
			return base.Id.ToString("N");
		}
	}

	internal IdentityType CurrentIdentityType => m_IdentityType;

	internal SPManagedAccount ManagedAccount => m_ManagedAccount;

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPProcessAccount" />.</returns>
	public SPProcessAccount ProcessAccount
	{
		get
		{
			if (null != m_ManagedAccount)
			{
				return new SPProcessAccount(m_ManagedAccount);
			}
			return new SPProcessAccount(GetSecurityIdentifier(), null);
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_ManagedAccount = value.ManagedAccount;
			m_IdentityType = value.IdentityType;
			m_IdentityChanged = true;
		}
	}

	public SPIisWebServiceApplicationPool()
	{
	}

	private SPIisWebServiceApplicationPool(string name, SPIisWebServiceSettings parent, IdentityType identityType, SPManagedAccount managedAccount, SPIisWebServiceApplicationPoolOptions options)
		: base(name, parent)
	{
		if (string.IsNullOrEmpty("name"))
		{
			throw new ArgumentNullException("name");
		}
		if (null == managedAccount && IdentityType.SpecificUser == identityType)
		{
			throw new ArgumentException();
		}
		if (null != managedAccount && IdentityType.SpecificUser != identityType)
		{
			throw new ArgumentException();
		}
		m_IdentityType = identityType;
		m_ManagedAccount = managedAccount;
		m_Options = options;
	}

	internal static SPIisWebServiceApplicationPool Create(SPFarm farm, string name, SPProcessAccount processAccount)
	{
		return Create(farm, name, processAccount, SPIisWebServiceApplicationPoolOptions.None);
	}

	internal static SPIisWebServiceApplicationPool Create(SPFarm farm, string name, SPProcessAccount processAccount, SPIisWebServiceApplicationPoolOptions options)
	{
		if (null == farm)
		{
			throw new ArgumentNullException("farm");
		}
		if (string.IsNullOrEmpty("name"))
		{
			throw new ArgumentNullException("name");
		}
		if (processAccount == null)
		{
			throw new ArgumentNullException("processAccount");
		}
		SPIisWebServiceSettings orCreateDefault = SPIisWebServiceSettings.GetOrCreateDefault(farm);
		IdentityType identityType;
		SPManagedAccount managedAccount;
		if (processAccount.SecurityIdentifier.IsWellKnown(WellKnownSidType.NetworkServiceSid))
		{
			identityType = IdentityType.NetworkService;
			managedAccount = null;
		}
		else if (processAccount.SecurityIdentifier.IsWellKnown(WellKnownSidType.LocalServiceSid))
		{
			identityType = IdentityType.LocalService;
			managedAccount = null;
		}
		else if (processAccount.SecurityIdentifier.IsWellKnown(WellKnownSidType.LocalSystemSid))
		{
			identityType = IdentityType.LocalSystem;
			managedAccount = null;
		}
		else
		{
			identityType = IdentityType.SpecificUser;
			managedAccount = processAccount.FindOrCreateManagedAccount();
		}
		return new SPIisWebServiceApplicationPool(name, orCreateDefault, identityType, managedAccount, options);
	}

	internal static SPIisWebServiceApplicationPool GetInstance(SPFarm farm, string name)
	{
		SPIisWebServiceSettings sPIisWebServiceSettings = SPIisWebServiceSettings.GetDefault(farm);
		if (null == sPIisWebServiceSettings)
		{
			return null;
		}
		return sPIisWebServiceSettings.GetChild<SPIisWebServiceApplicationPool>(name);
	}

	public static SPIisWebServiceApplicationPool UpgradeFromProcessIdentity(SPProcessIdentity processIdentity, string name)
	{
		if (null == processIdentity)
		{
			throw new ArgumentNullException("processIdentity");
		}
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (!SPManager.PeekIsUpgradeRunning())
		{
			throw new InvalidOperationException();
		}
		SPFarm localOrThrow = SPFarm.LocalOrThrow;
		SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = GetInstance(localOrThrow, name);
		if (null == sPIisWebServiceApplicationPool)
		{
			NTAccount nTAccount = new NTAccount(processIdentity.Username);
			SecurityIdentifier sid = (SecurityIdentifier)nTAccount.Translate(typeof(SecurityIdentifier));
			if (SPServerRole.SingleServer == SPServer.LocalServerRole)
			{
				ULS.SendTraceTag(7905496u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
				IdentityType identityType = SPProcessAccount.GetIdentityType(sid);
				if (IdentityType.LocalService == identityType)
				{
					sid = new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null);
				}
			}
			SPProcessAccount processAccount = SPProcessAccount.LookupManagedAccount(sid);
			sPIisWebServiceApplicationPool = Create(localOrThrow, name, processAccount);
			sPIisWebServiceApplicationPool.Update();
		}
		return sPIisWebServiceApplicationPool;
	}

	internal static SPIisWebServiceApplicationPool EnsureSystemDefault()
	{
		return Ensure(SPFarm.Local, "SharePoint Web Services System");
	}

	internal static SPIisWebServiceApplicationPool Ensure(SPFarm farm, string name)
	{
		if (null == farm)
		{
			return null;
		}
		SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = GetInstance(farm, name);
		if (null == sPIisWebServiceApplicationPool)
		{
			SPProcessIdentity sPProcessIdentity = null;
			string key = string.Format(CultureInfo.InvariantCulture, "{0}__ConfigureWithAppPoolAccount", new object[1] { name.Replace(' ', '_') });
			if (farm.InitializationSettings.GetValue<bool>(key))
			{
				sPProcessIdentity = GetApplicationPoolIdentity(farm);
			}
			if (sPProcessIdentity == null)
			{
				SPTimerService timerService = farm.TimerService;
				if (null == timerService)
				{
					return null;
				}
				sPProcessIdentity = timerService.ProcessIdentity;
				if (null == sPProcessIdentity)
				{
					return null;
				}
				ULS.SendTraceTag(5256786u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Creating app pool with timer service credential.");
			}
			sPIisWebServiceApplicationPool = Create(farm, name, new SPProcessAccount(sPProcessIdentity), SPIisWebServiceApplicationPoolOptions.UseObjectNameAsIisObjectName);
			sPIisWebServiceApplicationPool.Update(ensure: true);
		}
		return sPIisWebServiceApplicationPool;
	}

	private static SPProcessIdentity GetApplicationPoolIdentity(SPFarm farm)
	{
		SPProcessIdentity sPProcessIdentity = null;
		PSCredential secret = null;
		if (farm.InitializationSettings.TryGetSecret<PSCredential>("SPIisWebServiceApplicationPool", out secret))
		{
			ULS.SendTraceTag(5256787u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Creating app pool with configured credential.  UserName: {0}.", secret.UserName);
			sPProcessIdentity = new SPProcessIdentity(string.Empty, farm);
			sPProcessIdentity.CurrentIdentityType = IdentityType.SpecificUser;
			sPProcessIdentity.Username = secret.UserName;
			sPProcessIdentity.SetPassword(secret.Password);
			sPProcessIdentity.Update(ensure: true);
		}
		return sPProcessIdentity;
	}

	internal static SPIisWebServiceApplicationPool EnsureSecurityTokenServiceDefault()
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			return null;
		}
		SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = GetInstance(local, "SecurityTokenServiceApplicationPool");
		if (null == sPIisWebServiceApplicationPool)
		{
			SPProcessAccount sPProcessAccount = null;
			if (SPServerRole.SingleServer == SPServer.LocalServerRole)
			{
				ULS.SendTraceTag(7905497u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
				sPProcessAccount = SPProcessAccount.LocalSystem;
			}
			else
			{
				SPTimerService timerService = local.TimerService;
				if (null == timerService)
				{
					return null;
				}
				SPProcessIdentity processIdentity = timerService.ProcessIdentity;
				if (null == processIdentity)
				{
					return null;
				}
				sPProcessAccount = new SPProcessAccount(processIdentity);
			}
			SPIisWebServiceApplicationPoolOptions sPIisWebServiceApplicationPoolOptions = SPIisWebServiceApplicationPoolOptions.RecycleDaily;
			sPIisWebServiceApplicationPoolOptions |= SPIisWebServiceApplicationPoolOptions.UseObjectNameAsIisObjectName;
			sPIisWebServiceApplicationPool = Create(local, "SecurityTokenServiceApplicationPool", sPProcessAccount, sPIisWebServiceApplicationPoolOptions);
			sPIisWebServiceApplicationPool.Update(ensure: true);
		}
		return sPIisWebServiceApplicationPool;
	}

	/// <returns>Returns <see cref="T:System.Security.Principal.SecurityIdentifier" />.</returns>
	public SecurityIdentifier GetSecurityIdentifier()
	{
		if (IdentityType.SpecificUser == m_IdentityType && null != m_ManagedAccount)
		{
			return m_ManagedAccount.Sid;
		}
		if (IdentityType.NetworkService == m_IdentityType)
		{
			return new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null);
		}
		if (IdentityType.LocalService == m_IdentityType)
		{
			return new SecurityIdentifier(WellKnownSidType.LocalServiceSid, null);
		}
		if (m_IdentityType == IdentityType.LocalSystem)
		{
			return new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null);
		}
		throw new NotSupportedException();
	}

	public override void Update()
	{
		if (!base.Parent.WasCreated)
		{
			base.Parent.Update(ensure: true);
		}
		if (null != m_ManagedAccount && !m_ManagedAccount.WasCreated)
		{
			m_ManagedAccount.Update(ensure: true);
		}
		base.Update();
		if (m_IdentityChanged)
		{
			m_IdentityChanged = false;
			RaiseProcessIdentityChangedEvent();
		}
	}

	internal void BeginProvision(SPIisWebServiceApplicationPoolProvisioningOptions options)
	{
		ProvisionLocal(options);
		SPIisWebServiceApplicationPoolProvisioningJobDefinition.ScheduleJobNow(this, options);
	}

	internal void ProvisionLocal()
	{
		ProvisionLocal(SPIisWebServiceApplicationPoolProvisioningOptions.None);
	}

	internal void ProvisionLocal(SPIisWebServiceApplicationPoolProvisioningOptions options)
	{
		if (!base.WasCreated)
		{
			throw new InvalidOperationException("Object must be updated before it can be provisioned.");
		}
		SPIisApplicationPoolSettings sPIisApplicationPoolSettings = new SPIisApplicationPoolSettings();
		sPIisApplicationPoolSettings.IdleTimeout = TimeSpan.Zero;
		sPIisApplicationPoolSettings.PeriodicRestartTime = TimeSpan.Zero;
		sPIisApplicationPoolSettings.GrantCreateProcessPrivileges = true;
		if ((m_Options & SPIisWebServiceApplicationPoolOptions.RecycleDaily) == SPIisWebServiceApplicationPoolOptions.RecycleDaily)
		{
			Random random = new Random();
			int hours = random.Next(1, 3);
			int minutes = random.Next(0, 59);
			TimeSpan value = new TimeSpan(hours, minutes, 0);
			ULS.SendTraceTag(4740995u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Monitorable, "Setting app pool to recycle daily. App pool name: {0} Time: {1}", IisObjectName, value.ToString());
			sPIisApplicationPoolSettings.PeriodicRestartSchedule = value;
		}
		if (SPIisWebServiceApplicationPoolProvisioningOptions.UpdateOnly == options)
		{
			sPIisApplicationPoolSettings.UpdateOnly = true;
		}
		if (null == m_ManagedAccount)
		{
			SPIisManager.ProvisionApplicationPool(IisObjectName, GetSecurityIdentifier(), sPIisApplicationPoolSettings);
		}
		else
		{
			SPIisManager.ProvisionApplicationPool(IisObjectName, m_ManagedAccount, sPIisApplicationPoolSettings);
		}
	}

	internal void UnprovisionLocal()
	{
	}

	internal void UpdateDependentApplications()
	{
		lock (s_SynchronizationLock)
		{
			SPPersistedDependencyCollection<SPIisWebServiceApplication> sPPersistedDependencyCollection = new SPPersistedDependencyCollection<SPIisWebServiceApplication>(this);
			SecurityIdentifier securityIdentifier = GetSecurityIdentifier();
			foreach (SPIisWebServiceApplication item in sPPersistedDependencyCollection)
			{
				try
				{
					item.RaiseOnProcessIdentityChangedEvent(securityIdentifier);
				}
				catch (Exception ex)
				{
					ULSEvent.eventWSS_OnProcessIdentityChangedEventFailure.Send(item.DisplayName, ex.Message);
					ULS.SendExceptionTag(1702311539u, ULSCat.msoulscat_WSS_Topology, ex);
				}
			}
		}
	}

	private void RaiseProcessIdentityChangedEvent()
	{
		if (SPServerRole.SingleServerFarm == SPServer.LocalServerRole || SPServerRole.SingleServer == SPServer.LocalServerRole)
		{
			if (SPServerRole.SingleServer == SPServer.LocalServerRole)
			{
				ULS.SendTraceTag(7905498u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			}
			UpdateDependentApplications();
		}
		else
		{
			SPIisWebServiceApplicationProcessIdentityUpdateJobDefinition.ScheduleNowAndWait(this);
		}
	}
}
