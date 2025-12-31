using System;
using System.Collections;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ServiceCollection : TopologyObjectCollectionBase
{
	private Guid m_ServiceClassId;

	private Guid m_ServerId;

	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public Service this[Guid serviceId]
	{
		get
		{
			if (Guid.Empty == serviceId)
			{
				return null;
			}
			Service result = null;
			if (Guid.Empty == m_ServerId)
			{
				foreach (SPServer server in base.Farm.Servers)
				{
					SPServiceInstance value = server.ServiceInstances.GetValue<SPServiceInstance>(serviceId);
					if (null != value)
					{
						result = (Service)CreateCollectionItem(value);
						break;
					}
				}
			}
			else
			{
				SPServer value2 = base.Farm.Servers.GetValue<SPServer>(m_ServerId);
				if (null != value2)
				{
					SPServiceInstance value3 = value2.ServiceInstances.GetValue<SPServiceInstance>(serviceId);
					if (null != value3)
					{
						result = (Service)CreateCollectionItem(value3);
					}
				}
			}
			return result;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="instance"></param>
	public Service this[string instance]
	{
		get
		{
			Service result = null;
			IEnumerator enumerator = GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					Service service = (Service)enumerator.Current;
					if (service != null && StringSupport.StringCompareInvariantCulture(instance, service.Instance, ignoreCase: true) == 0)
					{
						result = service;
						break;
					}
				}
			}
			finally
			{
				IDisposable disposable = enumerator as IDisposable;
				if (disposable != null)
				{
					disposable.Dispose();
				}
			}
			return result;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="topologyManager"></param>
	/// <param name="serviceClass"></param>
	protected internal ServiceCollection(TopologyManager topologyManager, Guid serviceClass)
		: base(topologyManager)
	{
		if (Guid.Empty == serviceClass)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "serviceClass");
		}
		m_ServiceClassId = serviceClass;
		m_ServerId = Guid.Empty;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="topologyManager"></param>
	/// <param name="serviceClass"></param>
	/// <param name="server"></param>
	protected internal ServiceCollection(TopologyManager topologyManager, Guid serviceClass, Server server)
		: base(topologyManager)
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
		m_ServerId = server.ID;
	}

	/// <summary>Obsolete.</summary>
	protected override SqlDataReader InitializeSqlCollection()
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="dataReader"></param>
	protected override object CreateSqlCollectionItem(SqlDataReader dataReader)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	protected override IEnumerator InitializeCollection()
	{
		if (m_ServiceClassId == DatabaseService.ServiceClass)
		{
			foreach (SPServer spServer in base.Farm.Servers)
			{
				if (Guid.Empty == m_ServerId || m_ServerId == spServer.Id)
				{
					SPDatabaseServiceInstanceCollection dbServiceInstances = new SPDatabaseServiceInstanceCollection(spServer);
					foreach (SPDatabaseServiceInstance item in dbServiceInstances)
					{
						yield return item;
					}
				}
			}
			yield break;
		}
		if (m_ServiceClassId == TeamWebService.ServiceClass)
		{
			foreach (SPServer spServer2 in base.Farm.Servers)
			{
				if (Guid.Empty == m_ServerId || m_ServerId == spServer2.Id)
				{
					SPWebServiceInstanceCollection spWssServiceInstances = new SPWebServiceInstanceCollection(spServer2);
					foreach (SPWebServiceInstance item2 in spWssServiceInstances)
					{
						yield return item2;
					}
				}
			}
			yield break;
		}
		if (m_ServiceClassId == WebService.ServiceClass)
		{
			foreach (SPServer spServer3 in base.Farm.Servers)
			{
				if (Guid.Empty == m_ServerId || m_ServerId == spServer3.Id)
				{
					PortalServiceInstanceCollection portalServiceInstances = new PortalServiceInstanceCollection(spServer3);
					foreach (PortalServiceInstance item3 in portalServiceInstances)
					{
						yield return item3;
					}
				}
			}
			yield break;
		}
		if (m_ServiceClassId == UserProfileService.ServiceClass)
		{
			foreach (SPServer spServer4 in base.Farm.Servers)
			{
				if (Guid.Empty == m_ServerId || m_ServerId == spServer4.Id)
				{
					UserProfileServiceInstanceCollection UserProfileServiceInstances = new UserProfileServiceInstanceCollection(spServer4);
					foreach (UserProfileServiceInstance item4 in UserProfileServiceInstances)
					{
						yield return item4;
					}
				}
			}
			yield break;
		}
		if (m_ServiceClassId == SearchService.ServiceClass)
		{
			foreach (SPServer spServer5 in base.Farm.Servers)
			{
				if (Guid.Empty == m_ServerId || m_ServerId == spServer5.Id)
				{
					SearchServiceInstanceCollection searchServiceInstances = new SearchServiceInstanceCollection(spServer5);
					foreach (SearchServiceInstance item5 in searchServiceInstances)
					{
						yield return item5;
					}
				}
			}
			yield break;
		}
		if (m_ServiceClassId == IndexService.ServiceClass)
		{
			yield break;
		}
		if (m_ServiceClassId == SmtpService.ServiceClass)
		{
			foreach (SPServer spServer6 in base.Farm.Servers)
			{
				if (Guid.Empty == m_ServerId || m_ServerId == spServer6.Id)
				{
					SPOutboundMailServiceInstanceCollection spOutboundMailServiceInstances = new SPOutboundMailServiceInstanceCollection(spServer6);
					foreach (SPOutboundMailServiceInstance item6 in spOutboundMailServiceInstances)
					{
						yield return item6;
					}
				}
			}
			yield break;
		}
		if (!(m_ServiceClassId == DocumentService.ServiceClass))
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceInstance"></param>
	protected override object CreateCollectionItem(object serviceInstance)
	{
		if (serviceInstance is SPDatabaseServiceInstance)
		{
			return new DatabaseService(base.TopologyManager, (SPDatabaseServiceInstance)serviceInstance);
		}
		if (serviceInstance is SPWebServiceInstance)
		{
			return new TeamWebService(base.TopologyManager, (SPWebServiceInstance)serviceInstance);
		}
		if (serviceInstance is PortalServiceInstance)
		{
			return new WebService(base.TopologyManager, (PortalServiceInstance)serviceInstance);
		}
		if (serviceInstance is SearchServiceInstance)
		{
			SearchServiceInstance serviceInstance2 = serviceInstance as SearchServiceInstance;
			return new SearchService(base.TopologyManager, serviceInstance2);
		}
		if (serviceInstance is SPOutboundMailServiceInstance)
		{
			return new SmtpService(base.TopologyManager, (SPOutboundMailServiceInstance)serviceInstance);
		}
		if (m_ServiceClassId == DocumentService.ServiceClass)
		{
			throw new NotSupportedException();
		}
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="service"></param>
	public Service Add(Service service)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		if (service.Class != m_ServiceClassId)
		{
			throw new ArgumentException("Invalid service class.", "service");
		}
		service.TopologyManager = base.TopologyManager;
		service.Commit();
		return service;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public void Remove(Guid serviceId)
	{
		if (Guid.Empty == serviceId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "serviceId");
		}
		if (Guid.Empty == m_ServerId)
		{
			foreach (SPServer server in base.Farm.Servers)
			{
				SPServiceInstance value = server.ServiceInstances.GetValue<SPServiceInstance>(serviceId);
				if (null != value)
				{
					value.Delete();
					break;
				}
			}
			return;
		}
		SPServer value2 = base.Farm.Servers.GetValue<SPServer>(m_ServerId);
		if (null != value2)
		{
			value2.ServiceInstances.Remove(serviceId);
		}
	}
}
