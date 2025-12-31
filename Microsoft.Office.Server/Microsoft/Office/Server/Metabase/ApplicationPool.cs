using System;
using System.DirectoryServices;
using System.Globalization;
using System.Security.Principal;

namespace Microsoft.Office.Server.Metabase;

internal class ApplicationPool : MetabaseObject
{
	private const string IdentityTypeProperty = "AppPoolIdentityType";

	private const string UserNameProperty = "WAMUserName";

	private const string PasswordProperty = "WAMUserPass";

	private const string AutoStartProperty = "AppPoolAutoStart";

	private const string IdleTimeoutProperty = "IdleTimeout";

	private const string PeriodicRestartTimeProperty = "PeriodicRestartTime";

	private const string PeriodicRestartScheduleProperty = "PeriodicRestartSchedule";

	private const string PeriodicRestartPrivateMemoryProperty = "PeriodicRestartPrivateMemory";

	private const string LogEventOnRecycleProperty = "LogEventOnRecycle";

	public ApplicationPoolIdentityType IdentityType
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

	public string UserName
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
					result = new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null).Translate(typeof(NTAccount)).Value;
					break;
				case ApplicationPoolIdentityType.LocalService:
					result = new SecurityIdentifier(WellKnownSidType.LocalServiceSid, null).Translate(typeof(NTAccount)).Value;
					break;
				case ApplicationPoolIdentityType.NetworkService:
					result = new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null).Translate(typeof(NTAccount)).Value;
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
				SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(value).Translate(typeof(SecurityIdentifier));
				if (securityIdentifier.IsWellKnown(WellKnownSidType.LocalSystemSid))
				{
					IdentityType = ApplicationPoolIdentityType.LocalSystem;
					return;
				}
				if (securityIdentifier.IsWellKnown(WellKnownSidType.LocalServiceSid))
				{
					IdentityType = ApplicationPoolIdentityType.LocalService;
					return;
				}
				if (securityIdentifier.IsWellKnown(WellKnownSidType.NetworkServiceSid))
				{
					IdentityType = ApplicationPoolIdentityType.NetworkService;
					return;
				}
				base.Properties["AppPoolIdentityType"].Value = ApplicationPoolIdentityType.Configurable;
				base.Properties["WAMUserName"].Value = value;
			}
			else
			{
				base.Properties["WAMUserName"].Clear();
			}
		}
	}

	public string Password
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

	public bool AutoStart
	{
		set
		{
			base.Properties["AppPoolAutoStart"].Value = value;
		}
	}

	public TimeSpan IdleTimeout
	{
		set
		{
			base.Properties["IdleTimeout"].Value = value.TotalMinutes;
		}
	}

	public TimeSpan PeriodicRestartTime
	{
		set
		{
			base.Properties["PeriodicRestartTime"].Value = value.TotalMinutes;
		}
	}

	public DateTime PeriodicRestartSchedule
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

	public int PeriodicRestartPrivateMemory
	{
		set
		{
			if (value < 0)
			{
				base.Properties["PeriodicRestartPrivateMemory"].Clear();
			}
			else
			{
				base.Properties["PeriodicRestartPrivateMemory"].Value = value.ToString(CultureInfo.InvariantCulture);
			}
		}
	}

	public ApplicationPoolRecycleReason LogEventOnRecycle
	{
		set
		{
			base.Properties["LogEventOnRecycle"].Value = value;
		}
	}

	public void Start()
	{
		base.Invoke("Start");
	}

	public void Stop()
	{
		base.Invoke("Stop");
	}

	public void Recycle()
	{
		base.Invoke("Recycle");
	}
}
