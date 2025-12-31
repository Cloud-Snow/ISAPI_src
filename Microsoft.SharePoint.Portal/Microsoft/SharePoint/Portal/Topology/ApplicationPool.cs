using System;
using System.DirectoryServices;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Utilities.Win32;

namespace Microsoft.SharePoint.Portal.Topology;

[Obsolete]
internal class ApplicationPool : DirectoryEntry
{
	internal const string DefaultPortalAppPoolName = "MSSharePointPortalAppPool";

	private const string IISAppPoolRoot = "IIS://localhost/w3svc/AppPools";

	private const string ApplicationPoolSchemaClassName = "IIsApplicationPool";

	private const string IdentityTypeProperty = "AppPoolIdentityType";

	private const string UserNameProperty = "WAMUserName";

	private const string PasswordProperty = "WAMUserPass";

	private const string AutoStartProperty = "AppPoolAutoStart";

	private const string IdleTimeoutProperty = "IdleTimeout";

	private const string PeriodicRestartTimeProperty = "PeriodicRestartTime";

	private const string PeriodicRestartScheduleProperty = "PeriodicRestartSchedule";

	private const string PeriodicRestartPrivateMemoryProperty = "PeriodicRestartPrivateMemory";

	private const string LogEventOnRecycleProperty = "LogEventOnRecycle";

	private const int MD_APP_POOL_RECYCLE_MEMORY = 8;

	private const int MD_APP_POOL_RECYCLE_ISAPI_UNHEALTHY = 16;

	private const int MD_APP_POOL_RECYCLE_ON_DEMAND = 32;

	private const int MD_APP_POOL_RECYCLE_PRIVATE_MEMORY = 128;

	internal new bool Exists
	{
		get
		{
			bool result = false;
			if (base.Path != null && base.Path.Length != 0)
			{
				try
				{
					result = DirectoryEntry.Exists(base.Path);
				}
				catch (COMException ex)
				{
					if (-2147024893 != ex.ErrorCode)
					{
						throw;
					}
				}
			}
			return result;
		}
	}

	internal ApplicationPoolIdentityType IdentityType
	{
		get
		{
			ApplicationPoolIdentityType result = ApplicationPoolIdentityType.Undefined;
			PropertyValueCollection propertyValueCollection = base.Properties["AppPoolIdentityType"];
			if (propertyValueCollection != null && 0 < propertyValueCollection.Count)
			{
				result = (ApplicationPoolIdentityType)propertyValueCollection[0];
			}
			return result;
		}
		set
		{
			if (!Enum.IsDefined(typeof(ApplicationPoolIdentityType), value))
			{
				throw new ArgumentOutOfRangeException("value");
			}
			if (ApplicationPoolIdentityType.Undefined != value)
			{
				base.Properties["AppPoolIdentityType"].Value = value;
				if (ApplicationPoolIdentityType.Configurable != value)
				{
					base.Properties["WAMUserName"].Clear();
					base.Properties["WAMUserPass"].Clear();
				}
			}
			else
			{
				base.Properties["AppPoolIdentityType"].Clear();
				base.Properties["WAMUserName"].Clear();
				base.Properties["WAMUserPass"].Clear();
			}
		}
	}

	internal string UserName
	{
		get
		{
			string result = null;
			PropertyValueCollection propertyValueCollection = base.Properties["AppPoolIdentityType"];
			if (propertyValueCollection != null && 0 < propertyValueCollection.Count)
			{
				switch ((ApplicationPoolIdentityType)propertyValueCollection[0])
				{
				case ApplicationPoolIdentityType.LocalSystem:
					result = AdvApi.LookupAccountByWellKnownSidType(AdvApi.WELL_KNOWN_SID_TYPE.WinLocalSystemSid);
					break;
				case ApplicationPoolIdentityType.LocalService:
					result = AdvApi.LookupAccountByWellKnownSidType(AdvApi.WELL_KNOWN_SID_TYPE.WinLocalServiceSid);
					break;
				case ApplicationPoolIdentityType.NetworkService:
					result = AdvApi.LookupAccountByWellKnownSidType(AdvApi.WELL_KNOWN_SID_TYPE.WinNetworkServiceSid);
					break;
				case ApplicationPoolIdentityType.Configurable:
				{
					PropertyValueCollection propertyValueCollection2 = base.Properties["WAMUserName"];
					if (propertyValueCollection2 != null && 0 < propertyValueCollection.Count)
					{
						result = (string)propertyValueCollection2[0];
					}
					break;
				}
				default:
					result = null;
					break;
				}
			}
			return result;
		}
		set
		{
			if (value != null)
			{
				base.Properties["AppPoolIdentityType"].Value = ApplicationPoolIdentityType.Configurable;
				base.Properties["WAMUserName"].Value = value;
			}
			else
			{
				base.Properties["WAMUserName"].Clear();
			}
		}
	}

	internal new string Password
	{
		get
		{
			string result = null;
			PropertyValueCollection propertyValueCollection = base.Properties["WAMUserPass"];
			if (propertyValueCollection != null && 0 < propertyValueCollection.Count)
			{
				result = (string)propertyValueCollection[0];
			}
			return result;
		}
		set
		{
			if (value != null)
			{
				base.Properties["WAMUserPass"].Value = value;
			}
			else
			{
				base.Properties["WAMUserPass"].Clear();
			}
		}
	}

	internal bool AutoStart
	{
		set
		{
			base.Properties["AppPoolAutoStart"].Value = value;
		}
	}

	internal TimeSpan IdleTimeout
	{
		set
		{
			base.Properties["IdleTimeout"].Value = value.TotalMinutes;
		}
	}

	internal TimeSpan PeriodicRestartTime
	{
		set
		{
			base.Properties["PeriodicRestartTime"].Value = value.TotalMinutes;
		}
	}

	internal DateTime PeriodicRestartSchedule
	{
		set
		{
			if (DateTime.MinValue != value)
			{
				base.Properties["PeriodicRestartSchedule"].Value = value.ToString("HH:mm", DateTimeFormatInfo.InvariantInfo);
			}
			else
			{
				base.Properties["PeriodicRestartSchedule"].Clear();
			}
		}
	}

	internal int PeriodicRestartPrivateMemory
	{
		set
		{
			if (value < 0)
			{
				base.Properties["PeriodicRestartPrivateMemory"].Clear();
			}
			else
			{
				base.Properties["PeriodicRestartPrivateMemory"].Value = value.ToString(NumberFormatInfo.InvariantInfo);
			}
		}
	}

	internal ApplicationPool(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		base.Path = "IIS://localhost/w3svc/AppPools/" + name;
	}

	private string GetNameFromPath()
	{
		string result = null;
		if (base.Path != null)
		{
			int num = base.Path.LastIndexOf('/');
			if (0 <= num)
			{
				result = base.Path.Substring(checked(num + 1));
			}
		}
		return result;
	}

	internal void Create(ApplicationPoolIdentityType identityType)
	{
		Create(identityType, null, null);
	}

	internal void Create(string userName, string password)
	{
		Create(ApplicationPoolIdentityType.Configurable, userName, password);
	}

	internal void Create(ApplicationPoolIdentityType identityType, string userName, string password)
	{
		if (ApplicationPoolIdentityType.Undefined == identityType)
		{
			throw new ArgumentOutOfRangeException("identityType");
		}
		if (ApplicationPoolIdentityType.Configurable == identityType)
		{
			if (userName == null)
			{
				throw new ArgumentNullException("userName");
			}
			if (password == null)
			{
				throw new ArgumentNullException("password");
			}
		}
		using DirectoryEntry directoryEntry = new DirectoryEntry("IIS://localhost/w3svc/AppPools");
		using DirectoryEntry directoryEntry2 = directoryEntry.Children.Add(GetNameFromPath(), "IIsApplicationPool");
		directoryEntry2.CommitChanges();
		base.Path = directoryEntry2.Path;
		base.Properties["AppPoolIdentityType"].Value = identityType;
		if (userName != null && password != null)
		{
			base.Properties["WAMUserName"].Value = userName;
			base.Properties["WAMUserPass"].Value = password;
		}
		IdleTimeout = TimeSpan.Zero;
		PeriodicRestartTime = TimeSpan.Zero;
		Random random = new Random();
		int minutes = random.Next(60);
		PeriodicRestartSchedule = DateTime.Today.Add(new TimeSpan(1, minutes, 0));
		PeriodicRestartPrivateMemory = 819200;
		base.Properties["LogEventOnRecycle"].Value = 184;
		CommitChanges();
	}
}
