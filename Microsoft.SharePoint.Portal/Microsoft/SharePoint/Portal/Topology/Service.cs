using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Service : TopologyObjectBase
{
	private Guid m_ServiceClassId = Guid.Empty;

	internal SPServiceInstance ServiceInstance => (SPServiceInstance)PersistedObject;

	/// <summary>Obsolete.</summary>
	public Guid Class => m_ServiceClassId;

	/// <summary>Obsolete.</summary>
	public string Instance
	{
		get
		{
			return ServiceInstance.Instance;
		}
		set
		{
			ServiceInstance.Instance = value;
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public Server Server
	{
		get
		{
			if (base.TopologyManager == null)
			{
				throw new InvalidOperationException();
			}
			return base.TopologyManager.Servers[ServiceInstance.Server.Id];
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceClass"></param>
	/// <param name="server"></param>
	public Service(Guid serviceClass, Server server)
		: this(serviceClass, null, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceClass"></param>
	/// <param name="serviceInstance"></param>
	/// <param name="server"></param>
	public Service(Guid serviceClass, string serviceInstance, Server server)
	{
		if (Guid.Empty == serviceClass)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "serviceClass");
		}
		if (server == null)
		{
			throw new ArgumentNullException("server");
		}
		m_ServiceClassId = serviceClass;
	}

	internal Service(TopologyManager tm, Guid serviceClass, SPServiceInstance serviceInstance)
		: base(tm)
	{
		if (Guid.Empty == serviceClass)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "serviceClass");
		}
		if (null == serviceInstance)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		m_ServiceClassId = serviceClass;
		Initialize(serviceInstance);
	}

	/// <summary>Obsolete.</summary>
	public bool IsActive()
	{
		bool result = false;
		TopologyManager topologyManager = base.TopologyManager;
		if (topologyManager != null && Status == TopologyStatus.Online)
		{
			Server server = Server;
			if (server != null && server.Status == TopologyStatus.Online)
			{
				result = true;
			}
		}
		return result;
	}
}
