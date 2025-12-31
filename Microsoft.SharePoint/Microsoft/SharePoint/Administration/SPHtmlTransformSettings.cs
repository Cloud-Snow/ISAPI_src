using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of HTML viewer settings.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPHtmlTransformSettings : SPAutoSerializingObject
{
	[Persisted]
	private bool m_Enabled;

	[Persisted]
	private string m_ServerLocation = string.Empty;

	[Persisted]
	private int m_MaximumCacheSize;

	[Persisted]
	private int m_MaximumFileSize;

	[Persisted]
	private int m_Timeout = 300;

	/// <summary>Gets or sets a value indicating whether the HTML viewing feature is turned on.</summary>
	/// <returns>true if the HTML viewing feature is turned on; otherwise, false. The default value is false. </returns>
	public bool Enabled
	{
		get
		{
			return m_Enabled;
		}
		set
		{
			m_Enabled = value;
		}
	}

	/// <summary>Gets or sets the path that specifies where the HTML viewer application is installed.</summary>
	/// <returns>A string containing the path. </returns>
	public string ServerLocation
	{
		get
		{
			return m_ServerLocation;
		}
		set
		{
			m_ServerLocation = value;
		}
	}

	/// <summary>Gets or sets the maximum size to allow for the HTML viewer cache in megabytes (MB). </summary>
	/// <returns>A 32-bit integer containing the cache size.</returns>
	public int MaximumCacheSize
	{
		get
		{
			return m_MaximumCacheSize;
		}
		set
		{
			m_MaximumCacheSize = value;
		}
	}

	/// <summary>Gets or sets the size in kilobytes (KB) of the largest file to view.</summary>
	/// <returns>A 32-bit integer containing the file size. </returns>
	public int MaximumFileSize
	{
		get
		{
			return m_MaximumFileSize;
		}
		set
		{
			m_MaximumFileSize = value;
		}
	}

	/// <summary>Gets or sets the amount of time that the service waits for HTML viewing to complete.</summary>
	/// <returns>A System.TimeSpan structure that specifies the amount of time that the service waits.</returns>
	public TimeSpan Timeout
	{
		get
		{
			return new TimeSpan(0, 0, m_Timeout);
		}
		set
		{
			m_Timeout = (int)value.TotalSeconds;
		}
	}

	/// <summary>Reserved for internal use. </summary>
	public SPHtmlTransformSettings()
	{
	}
}
