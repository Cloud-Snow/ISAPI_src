using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TopologyLock
{
	private Guid m_Cookie;

	private string m_Owner;

	private string m_Client;

	private DateTime m_DateTime;

	private static object m_LockObject = new object();

	/// <summary>Obsolete.</summary>
	public bool IsHeld => Guid.Empty != m_Cookie;

	/// <summary>Obsolete.</summary>
	public string Owner => m_Owner;

	/// <summary>Obsolete.</summary>
	public string Client => m_Client;

	/// <summary>Obsolete.</summary>
	public DateTime DateTime => m_DateTime;

	internal TopologyLock(TopologyManager topologyManager)
	{
		if (topologyManager == null)
		{
			throw new ArgumentNullException("topologyManager");
		}
		m_Cookie = Guid.Empty;
		m_Owner = null;
		m_Client = null;
		m_DateTime = DateTime.MaxValue;
	}

	/// <summary>Obsolete.</summary>
	public bool Acquire()
	{
		return Acquire(force: false);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="force"></param>
	public bool Acquire(bool force)
	{
		if (IsHeld && !force)
		{
			throw new InvalidOperationException("An attempt was made to acquire a lock that is already held.");
		}
		bool flag = false;
		lock (m_LockObject)
		{
			return true;
		}
	}

	/// <summary>Obsolete.</summary>
	public bool Release()
	{
		return Release(force: false);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="force"></param>
	public bool Release(bool force)
	{
		bool result = false;
		lock (m_LockObject)
		{
			if (!force && !IsHeld)
			{
				result = true;
			}
		}
		return result;
	}
}
