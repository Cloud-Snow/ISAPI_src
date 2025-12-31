using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("91B99289-CBAF-4799-9382-5E7D2F659D5F")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPWnsConfigurationSettings : SPPersistedObject, ISPWnsConfigurationSettings
{
	internal const string DefaultName = "Wns Configuration Settings";

	internal const string MaxConnectionFailureRetriesPropertyName = "Wns_MaxConnectionFailureRetries";

	internal const string MaxAuthFailureRetriesPropertyName = "Wns_MaxAuthFailureRetries";

	internal const string DefaultContinueAfterSecondsPropertyName = "Wns_DefaultContinueAfterSeconds";

	internal const string MinContinueAfterSecondsPropertyName = "Wns_MinContinueAfterSeconds";

	internal const string MaxContinueAfterSecondsPropertyName = "Wns_MaxContinueAfterSeconds";

	internal const string BatchLimitPropertyName = "Wns_BatchLimit";

	internal const string NotificationBatchTimeoutPropertyName = "Wns_NotificationBatchTimeout";

	internal const uint c_MaxAuthFailureRetries = 1u;

	internal const uint c_MaxConnectionFailureRetries = 3u;

	internal const uint c_DefaultContinueAfterSeconds = 120u;

	internal const uint c_MinContinueAfterSeconds = 30u;

	internal const uint c_MaxContinueAfterSeconds = 600u;

	internal const uint c_BatchLimit = 10u;

	internal const uint c_NotificationBatchTimeout = 10000u;

	[Persisted]
	private Uri m_authTokenUrl;

	[Persisted]
	private string m_strChannelScope;

	[Persisted]
	private string m_strClientId;

	[Persisted]
	private long m_MaxAlertsPerListForUser = 5L;

	public long MaxAlertsPerListForUser
	{
		get
		{
			return m_MaxAlertsPerListForUser;
		}
		set
		{
			if (!base.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_MaxAlertsPerListForUser = value;
		}
	}

	public Uri AuthTokenUrl
	{
		get
		{
			return m_authTokenUrl;
		}
		set
		{
			if (!base.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_authTokenUrl = value;
		}
	}

	public string ChannelScope
	{
		get
		{
			return m_strChannelScope;
		}
		set
		{
			if (!base.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_strChannelScope = value;
		}
	}

	public string ClientId
	{
		get
		{
			return m_strClientId;
		}
		set
		{
			if (!base.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_strClientId = value;
		}
	}

	public string ClientSecret
	{
		internal get
		{
			SPFarm farm = base.Farm;
			if (farm != null)
			{
				if (!farm.CurrentUserIsAdministrator())
				{
					throw new SecurityException(SPResource.GetString("AccessDenied"));
				}
				SPEncryptedString sPEncryptedString = (SPEncryptedString)farm.GetObject(string.Empty, base.Id, typeof(SPEncryptedString));
				if (sPEncryptedString != null)
				{
					return SPSecureString.ToString(sPEncryptedString.SecureStringValue);
				}
			}
			return null;
		}
		set
		{
			SPFarm farm = base.Farm;
			if (!farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			SetClientSecret(farm, ClientSecret, value);
		}
	}

	string ISPWnsConfigurationSettings.ClientSecretInternal => ClientSecret;

	uint ISPWnsConfigurationSettings.MaxAuthFailureRetries => GetValueOrDefault("Wns_MaxAuthFailureRetries", 1u);

	uint ISPWnsConfigurationSettings.MaxConnectionFailureRetries => GetValueOrDefault("Wns_MaxConnectionFailureRetries", 3u);

	uint ISPWnsConfigurationSettings.DefaultContinueAfterSeconds => GetValueOrDefault("Wns_DefaultContinueAfterSeconds", 120u);

	uint ISPWnsConfigurationSettings.MinContinueAfterSeconds => GetValueOrDefault("Wns_MinContinueAfterSeconds", 30u);

	uint ISPWnsConfigurationSettings.MaxContinueAfterSeconds => GetValueOrDefault("Wns_MaxContinueAfterSeconds", 600u);

	uint ISPWnsConfigurationSettings.NotificationBatchSize => GetValueOrDefault("Wns_BatchLimit", 10u);

	uint ISPWnsConfigurationSettings.NotificationBatchTimeout => GetValueOrDefault("Wns_NotificationBatchTimeout", 10000u);

	public SPWnsConfigurationSettings()
	{
	}

	internal SPWnsConfigurationSettings(string name, SPWebApplication webApp)
		: base(name, webApp)
	{
	}

	internal void InitializeSettings(SPFarm farm)
	{
		SPFarmInitializationSettings initializationSettings = farm.InitializationSettings;
		if (!initializationSettings.ContainsKey("WNS_ClientScope"))
		{
			return;
		}
		if (!farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		try
		{
			string secret = null;
			if (!initializationSettings.TryGetSecret<string>("WNS_ClientSecret", out secret))
			{
				throw new InvalidOperationException("Could not get SkyDriveClientSyncAppSecret");
			}
			SetClientSecret(farm, null, secret);
			m_strChannelScope = initializationSettings.GetValue<string>("WNS_ClientScope");
			m_strClientId = initializationSettings.GetValue<string>("WNS_ClientId");
			m_authTokenUrl = new Uri(initializationSettings.GetValue<string>("WNS_AuthTokenUrl"));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5007112u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Ignoring error trying to configure WNS settings. {0}", ex);
		}
	}

	private uint GetValueOrDefault(string propertyName, uint defaultValue)
	{
		if (base.Properties.ContainsKey(propertyName))
		{
			return Convert.ToUInt32(base.Properties[propertyName], CultureInfo.InvariantCulture);
		}
		return defaultValue;
	}

	private void SetClientSecret(SPFarm farm, string strCurrentSecret, string strNewSecret)
	{
		if (strCurrentSecret == null || !StringComparer.Ordinal.Equals(strNewSecret, strCurrentSecret))
		{
			SPEncryptedString sPEncryptedString = (SPEncryptedString)farm.GetObject(string.Empty, base.Id, typeof(SPEncryptedString));
			if (sPEncryptedString == null)
			{
				sPEncryptedString = new SPEncryptedString(string.Empty, farm.GetObject(base.Id), farmIsParent: false);
			}
			sPEncryptedString.UpdateSecureStringValue(SPSecureString.FromString(strNewSecret));
		}
	}
}
