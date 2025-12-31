using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents Information Rights Management (IRM) settings that are used in Windows SharePoint Services to help protect the use and distribution of documents.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPIrmSettings : SPAutoSerializingObject
{
	[Persisted]
	private bool m_IrmEnabled;

	[Persisted]
	private bool m_IrmEnabledNonRMS;

	[Persisted]
	private bool m_IrmUseAD = true;

	[Persisted]
	private bool m_IrmSubscriptionScopeSettingsEnabled;

	[Persisted]
	private string m_IrmCertServer = "";

	[Persisted]
	private string m_IrmServiceCertificateName = "";

	[Persisted]
	private bool m_IrmUseOauth;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private uint m_IrmChanges;

	/// <summary>Gets or sets a Boolean value that specifies whether to enable Information Rights Management (IRM) locally for sites.</summary>
	/// <returns>true to enable IRM locally for sites; otherwise, false.</returns>
	public bool IrmRMSEnabled
	{
		get
		{
			return m_IrmEnabled;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmEnabled = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to enable Information Rights Management (IRM) addins.</summary>
	/// <returns>true to enable IRM addins; otherwise, false.</returns>
	public bool IrmAddinsEnabled
	{
		get
		{
			return m_IrmEnabledNonRMS;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmEnabledNonRMS = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to find Information Rights Management (IRM) servers by using Active Directory.</summary>
	/// <returns>true to find IRM servers by using Active Directory Domain Services; otherwise, false.</returns>
	public bool IrmRMSUseAD
	{
		get
		{
			return m_IrmUseAD;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmUseAD = value;
		}
	}

	public bool IrmSubscriptionScopeSettingsEnabled
	{
		get
		{
			return m_IrmSubscriptionScopeSettingsEnabled;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmSubscriptionScopeSettingsEnabled = value;
		}
	}

	internal string IrmServiceAuthenticationCertificateName
	{
		get
		{
			return m_IrmServiceCertificateName;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmServiceCertificateName = value;
		}
	}

	/// <summary>Gets or sets the certification server that is used in Information Rights Management (IRM).</summary>
	/// <returns>A string that specifies the certification server.</returns>
	public string IrmRMSCertServer
	{
		get
		{
			return m_IrmCertServer;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmCertServer = value;
		}
	}

	/// <summary>Gets or sets the number of times the Information Rights Management (IRM) settings have been changed.</summary>
	/// <returns>An unsigned 32-bit integer that specifies the number of times IRM settings have been changed.</returns>
	public uint IrmChanges
	{
		get
		{
			return m_IrmChanges;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmChanges = value;
		}
	}

	public bool IrmUseOauth
	{
		get
		{
			return m_IrmUseOauth;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_IrmUseOauth = value;
		}
	}

	public SPIrmSettings()
	{
	}
}
