using System;
using System.ComponentModel;
using System.Configuration;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Configuration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("e2fb2962-9264-41d9-a97e-c923d8e431a5")]
[ServiceBehavior(IncludeExceptionDetailInFaults = true)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class NotesWebApplicationProxy : SPIisWebServiceApplicationProxy, IDisposable
{
	[Persisted]
	private SPServiceLoadBalancer m_LoadBalancer;

	private ChannelFactory<INotesWebServiceApplication> _ChannelFactory;

	private object _ChannelFactoryLock = new object();

	private string _EndpointConfigurationName;

	public override string DisplayName => TypeName;

	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceProxyName);

	public NotesWebApplicationProxy()
	{
	}

	internal NotesWebApplicationProxy(string name, NotesWebServiceProxy serviceProxy, Uri serviceApplicationAddress)
		: base(name, serviceProxy, serviceApplicationAddress)
	{
		m_LoadBalancer = new SPRoundRobinServiceLoadBalancer(serviceApplicationAddress);
	}

	public override void Provision()
	{
		m_LoadBalancer.Provision();
		base.Provision();
		Update();
	}

	public override void Unprovision(bool deleteData)
	{
		m_LoadBalancer.Unprovision();
		base.Unprovision(deleteData);
		Update();
	}

	[Browsable(true)]
	public SERVERITEM[] EnumerateServers()
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("EnumerateServers"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.EnumerateServers();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198639u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in EnumerateServers : ", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	[Browsable(true)]
	public SERVERITEM GetServer(string serverName)
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("GetServer"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.GetServer(serverName);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198640u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in GetServer : ", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	[Browsable(true)]
	public DATABASEITEMID[] EnumerateDatabases(string serverName, string lastSeenDatabase)
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("EnumerateDatabases"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.EnumerateDatabases(serverName, lastSeenDatabase);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198641u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in EnumerateDatabases : ", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	[Browsable(true)]
	public DATABASEITEM GetDatabase(string databaseName)
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("GetDatabase"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.GetDatabase(databaseName);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198642u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in GetDatabase : {0}", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	[Browsable(true)]
	public NOTESITEM[] EnumerateItems(string databasePath, string lastSeenItem)
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("EnumerateItems"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.EnumerateItems(databasePath, lastSeenItem);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198643u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in EnumerateItems : ", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	[Browsable(true)]
	public NOTESITEM FetchItem(string itemId)
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("FetchItem"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.FetchItem(itemId);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198644u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in FetchItem : ", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	[Browsable(true)]
	public NOTESATTACHMENT FetchAttachment(string itemId, string attachmentName)
	{
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = m_LoadBalancer.BeginOperation();
		try
		{
			INotesWebServiceApplication channel = GetChannel(sPServiceLoadBalancerContext.EndpointAddress);
			using (new SPMonitoredScope("FetchAttachment"))
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return channel.FetchAttachment(itemId, attachmentName);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698198645u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception in FetchAttachment : ", ex.ToString());
			if (sPServiceLoadBalancerContext != null)
			{
				sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
			}
			throw;
		}
		finally
		{
			sPServiceLoadBalancerContext?.EndOperation();
		}
	}

	private INotesWebServiceApplication GetChannel(Uri address)
	{
		EndpointAddress address2 = new EndpointAddress(address);
		string endpointConfigurationName = GetEndpointConfigurationName(address);
		if (_ChannelFactory == null || endpointConfigurationName != _EndpointConfigurationName)
		{
			lock (_ChannelFactoryLock)
			{
				if (_ChannelFactory == null || endpointConfigurationName != _EndpointConfigurationName)
				{
					Configuration configuration = OpenClientConfiguration(SPUtility.GetCurrentGenericSetupPath("WebClients\\LotusNotes"));
					using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
					{
						_ChannelFactory = new ConfigurationChannelFactory<INotesWebServiceApplication>(endpointConfigurationName, configuration, null);
					}
					_ChannelFactory.ConfigureCredentials(SPServiceAuthenticationMode.Claims);
					_EndpointConfigurationName = endpointConfigurationName;
				}
			}
		}
		return _ChannelFactory.CreateChannelAsProcess(address2);
	}

	private static string GetEndpointConfigurationName(Uri address)
	{
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		if (address.Scheme == Uri.UriSchemeHttps)
		{
			return "https";
		}
		return "http";
	}

	public void Dispose()
	{
		if (_ChannelFactory != null)
		{
			((IDisposable)_ChannelFactory).Dispose();
			_ChannelFactory = null;
		}
	}
}
