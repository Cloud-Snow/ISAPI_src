using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a server binding for a site that uses Secure Socket Layer (SSL) and secure hypertext transfer protocol (HTTPS).</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSecureBinding : SPAutoSerializingObject
{
	[Persisted]
	private string m_hostHeader = string.Empty;

	[Persisted]
	private int m_port = 443;

	private int m_hashValue;

	public string HostHeader
	{
		get
		{
			if (m_hostHeader == null)
			{
				return string.Empty;
			}
			return m_hostHeader;
		}
		set
		{
			m_hostHeader = value;
		}
	}

	/// <summary>Gets or sets the port number for the binding.</summary>
	/// <returns>A 32-bit integer that specifies the port number.</returns>
	public int Port
	{
		get
		{
			return m_port;
		}
		set
		{
			m_port = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPSecureBinding" /> class based on default parameters.</summary>
	public SPSecureBinding()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPSecureBinding" /> class based on the specified binding.</summary>
	/// <param name="binding">A string that contains the binding in the format <paramref name="ip" />:<paramref name="port" />.</param>
	public SPSecureBinding(string binding)
	{
		if (binding == null)
		{
			throw new ArgumentNullException("binding");
		}
		string[] array = binding.Split(':');
		Port = int.Parse(array[1], NumberFormatInfo.InvariantInfo);
		HostHeader = array[2];
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		if (m_hashValue == 0)
		{
			string text = string.Empty;
			if (!string.IsNullOrEmpty(HostHeader))
			{
				text = HostHeader;
			}
			m_hashValue = Port ^ text.GetHashCode();
		}
		return m_hashValue;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object o)
	{
		if (o == null)
		{
			return false;
		}
		if (!(o is SPSecureBinding sPSecureBinding))
		{
			return false;
		}
		string text = m_hostHeader;
		if (string.IsNullOrEmpty(text))
		{
			text = string.Empty;
		}
		string text2 = sPSecureBinding.m_hostHeader;
		if (string.IsNullOrEmpty(text2))
		{
			text2 = string.Empty;
		}
		if (Port == sPSecureBinding.Port)
		{
			return string.Equals(text, text2, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}
}
