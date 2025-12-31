using System;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents the settings that are related to Web page security validation.</summary>
[Guid("CBABD173-17C9-4a8f-9EC0-7A2A313ED8ED")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPFormDigestSettings : SPAutoSerializingObject
{
	[Persisted]
	private bool m_Enabled;

	[Persisted]
	private bool m_Expires;

	[Persisted]
	private int m_Timeout;

	/// <summary>Gets or sets a value that determines whether security validation is included with all form pages. </summary>
	/// <returns>true to include the security validation with all form pages; otherwise, false. The default value is true. </returns>
	public bool Enabled
	{
		get
		{
			return m_Enabled;
		}
		set
		{
			if (null == m_ContainingObject || !m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (value)
			{
				m_ContainingObject.m_SkipCanaryValidation = true;
			}
			m_Enabled = value;
		}
	}

	/// <summary>Gets or sets a value specifying whether security validation can expire, and requires that the page be refreshed before the form can be submitted. </summary>
	/// <returns>true if the security validation expires based on the <see cref="P:Microsoft.SharePoint.Administration.SPFormDigestSettings.Timeout" /> value, requiring the user to refresh the page before submitting the form; otherwise, false. The default value is true.</returns>
	public bool Expires
	{
		get
		{
			return m_Expires;
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_Expires = value;
		}
	}

	/// <summary>Gets or sets the amount of time before security validation expires. </summary>
	/// <returns>A System.TimeSpan object that contains the amount of time in total minutes before security validation expires. The default value is 30 minutes. </returns>
	public TimeSpan Timeout
	{
		get
		{
			return new TimeSpan(0, m_Timeout, 0);
		}
		set
		{
			if (!m_ContainingObject.Farm.CurrentUserIsAdministrator())
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_Timeout = Convert.ToInt32(value.TotalMinutes);
		}
	}

	/// <summary>Reserved for internal use. </summary>
	public SPFormDigestSettings()
	{
		m_Enabled = true;
		m_Expires = true;
		m_Timeout = 30;
	}
}
