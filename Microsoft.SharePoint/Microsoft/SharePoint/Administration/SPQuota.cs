using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a quota that limits the system resources that are allocated to users.</summary>
[Guid("0744D79A-CB14-4ba4-8FDA-32161133D87D")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPQuota : SPAutoSerializingObject
{
	protected const double c_DefaultUserCodeMaximumLevel = 300.0;

	protected const double c_DefaultUserCodeWarningLevel = 100.0;

	private SPSite m_Site;

	[Persisted]
	private ushort m_QuotaId;

	[Persisted]
	private long m_StorageQuota;

	[Persisted]
	private int m_UserQuota;

	[Persisted]
	private long m_StorageWarning;

	[Persisted]
	private double m_UserCodeMaximumLevel;

	[Persisted]
	private double m_UserCodeWarningLevel;

	/// <summary>Gets or sets the ID for the quota. </summary>
	/// <returns>An unsigned 16-bit integer that specifies the ID. The default value is 0 (zero).</returns>
	public ushort QuotaID
	{
		get
		{
			return m_QuotaId;
		}
		set
		{
			m_QuotaId = value;
			Update();
		}
	}

	/// <summary>Gets or sets a limit on all disk space used by the site collection. </summary>
	/// <returns>A 64-bit integer that specifies the limit on disk space used. The default value is 0 (zero).</returns>
	public long StorageMaximumLevel
	{
		get
		{
			return m_StorageQuota;
		}
		set
		{
			if (value < m_StorageWarning)
			{
				throw new ArgumentOutOfRangeException(SPResource.GetString("StorageMaxLevelRange"));
			}
			m_StorageQuota = value;
			Update();
		}
	}

	/// <summary>Gets or sets the maximum number of users that can be invited to the site collection when the account mode for Active Directory Domain Services (AD DS)is enabled. </summary>
	/// <returns>A 32-bit integer that specifies the maximum number of subscribers. The default value is 0 (zero).</returns>
	public int InvitedUserMaximumLevel
	{
		get
		{
			return m_UserQuota;
		}
		set
		{
			m_UserQuota = value;
			Update();
		}
	}

	/// <summary>Gets or sets a storage warning level for when administrators of the site collection receive advance notice before available storage is expended.</summary>
	/// <returns>A 64-bit integer that specifies the warning level. The default value is 0 (zero).</returns>
	public long StorageWarningLevel
	{
		get
		{
			return m_StorageWarning;
		}
		set
		{
			if (value < 0 || value > m_StorageQuota)
			{
				throw new ArgumentOutOfRangeException(SPResource.GetString("StorageWarnLevelRange"));
			}
			m_StorageWarning = value;
			Update();
		}
	}

	public double UserCodeWarningLevel
	{
		get
		{
			return m_UserCodeWarningLevel;
		}
		set
		{
			if (value < 0.0 || value > m_UserCodeMaximumLevel)
			{
				throw new ArgumentOutOfRangeException(SPResource.GetString("ResourceUsageMaxLevelRange"));
			}
			m_UserCodeWarningLevel = value;
			Update();
		}
	}

	public double UserCodeMaximumLevel
	{
		get
		{
			return m_UserCodeMaximumLevel;
		}
		set
		{
			if (value < m_UserCodeWarningLevel)
			{
				throw new ArgumentOutOfRangeException(SPResource.GetString("ResourceUsageWarnLevelRange"));
			}
			m_UserCodeMaximumLevel = value;
			Update();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPQuota" /> class.</summary>
	public SPQuota()
	{
	}

	internal SPQuota(SPSite site)
	{
		m_Site = site;
		int plUserQuota = 0;
		site.Request.GetSiteQuota(site.DefaultPageUrl, out m_QuotaId, out m_StorageQuota, out m_StorageWarning, out plUserQuota, out m_UserCodeMaximumLevel, out m_UserCodeWarningLevel);
		if (site.WebApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts)
		{
			m_UserQuota = plUserQuota;
		}
	}

	internal void Update()
	{
		if (m_Site == null)
		{
			return;
		}
		if (m_UserQuota != 0 && !m_Site.WebApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts)
		{
			throw new ArgumentException(SPResource.GetString("UserQuotaUnsupported"));
		}
		if (!SPFarm.LocalOrThrow.CurrentUserIsAdministrator() && m_Site.CurrentUserIsTenantAdmin())
		{
			m_Site.Request.SetSiteQuota(m_Site.DefaultPageUrl, QuotaID, StorageMaximumLevel, StorageWarningLevel, InvitedUserMaximumLevel, m_UserCodeMaximumLevel, m_UserCodeWarningLevel, bForSSC: true);
			return;
		}
		bool administratorOperationMode = m_Site.AdministratorOperationMode;
		m_Site.AdministratorOperationMode = true;
		try
		{
			m_Site.Request.SetSiteQuota(m_Site.DefaultPageUrl, QuotaID, StorageMaximumLevel, StorageWarningLevel, InvitedUserMaximumLevel, m_UserCodeMaximumLevel, m_UserCodeWarningLevel, bForSSC: false);
		}
		finally
		{
			m_Site.AdministratorOperationMode = administratorOperationMode;
		}
	}

	internal void InitializeFromClone(SPQuota master)
	{
		if (master == null)
		{
			m_QuotaId = 0;
			m_StorageQuota = 0L;
			m_UserQuota = 0;
			m_StorageWarning = 0L;
			m_UserCodeMaximumLevel = 300.0;
			m_UserCodeWarningLevel = 100.0;
		}
		else
		{
			m_UserQuota = master.InvitedUserMaximumLevel;
			m_StorageWarning = master.StorageWarningLevel;
			m_StorageQuota = master.StorageMaximumLevel;
			m_QuotaId = master.QuotaID;
			m_UserCodeMaximumLevel = master.UserCodeMaximumLevel;
			m_UserCodeWarningLevel = master.UserCodeWarningLevel;
		}
	}
}
