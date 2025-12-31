using System;
using System.Globalization;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration;

public class SPMigrationMappingData
{
	private bool m_IncludesKey;

	private string m_MigratedName;

	private SPClaim m_MigratedNameClaim;

	private string m_MigratedKey;

	private SPClaim m_MigratedKeyClaim;

	public virtual bool IncludesKey
	{
		get
		{
			return m_IncludesKey;
		}
		protected set
		{
			m_IncludesKey = value;
		}
	}

	public virtual string MigratedName
	{
		get
		{
			return m_MigratedName;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				ULS.SendTraceTag(6943744u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The value is null or empty.");
				throw new ArgumentNullException("value");
			}
			m_MigratedNameClaim = null;
			m_MigratedName = value;
		}
	}

	internal SPClaim MigratedNameClaim
	{
		get
		{
			SPClaim result = null;
			if (m_MigratedNameClaim != null)
			{
				result = m_MigratedNameClaim;
			}
			else if (SPClaimProviderManager.IsEncodedClaim(m_MigratedName))
			{
				try
				{
					m_MigratedNameClaim = SPClaimProviderManager.Local.DecodeClaim(m_MigratedName);
					result = m_MigratedNameClaim;
				}
				catch (Exception)
				{
				}
			}
			return result;
		}
	}

	public virtual string MigratedKey
	{
		get
		{
			return m_MigratedKey;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				ULS.SendTraceTag(6943745u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The value is null or empty.");
				throw new ArgumentNullException("value");
			}
			m_MigratedKeyClaim = null;
			m_MigratedKey = value;
			m_IncludesKey = true;
		}
	}

	internal SPClaim MigratedKeyClaim
	{
		get
		{
			SPClaim result = null;
			if (m_MigratedKeyClaim != null)
			{
				result = m_MigratedKeyClaim;
			}
			else if (SPClaimProviderManager.IsEncodedClaim(m_MigratedKey))
			{
				try
				{
					m_MigratedKeyClaim = SPClaimProviderManager.Local.DecodeClaim(m_MigratedKey);
					result = m_MigratedKeyClaim;
				}
				catch (Exception)
				{
				}
			}
			return result;
		}
	}

	protected SPMigrationMappingData()
	{
	}

	public SPMigrationMappingData(string newName)
	{
		if (string.IsNullOrEmpty(newName))
		{
			ULS.SendTraceTag(6943713u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The newName is null or empty.");
			throw new ArgumentNullException("newName");
		}
		m_MigratedName = newName;
		m_IncludesKey = false;
	}

	public SPMigrationMappingData(string newName, string newKey)
	{
		if (string.IsNullOrEmpty(newName))
		{
			ULS.SendTraceTag(6943714u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The newName is null or empty.");
			throw new ArgumentNullException("newName");
		}
		if (string.IsNullOrEmpty(newKey))
		{
			ULS.SendTraceTag(6943715u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The newKey is null or empty.");
			throw new ArgumentNullException("newKey");
		}
		m_MigratedName = newName;
		m_MigratedKey = newKey;
		m_IncludesKey = true;
	}

	internal virtual string LogString()
	{
		return string.Format(CultureInfo.InvariantCulture, "Mapped Name: '{0}', Mapped Key '{1}'", new object[2]
		{
			m_MigratedName ?? string.Empty,
			m_MigratedKey ?? string.Empty
		});
	}
}
