using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Word.Server;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.ConversionServices.Service;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class LoadBalancer : SPServiceLoadBalancer, IFormattable
{
	internal class RoundRobinUriCollection
	{
		private List<LoadBalancedUriEndpoint> m_Addresses;

		private int m_AddressIndex;

		internal List<LoadBalancedUriEndpoint> Addresses => m_Addresses;

		internal int AddressIndex
		{
			get
			{
				return m_AddressIndex;
			}
			set
			{
				if (value < Addresses.Count)
				{
					m_AddressIndex = value;
				}
				else
				{
					m_AddressIndex = -1;
				}
			}
		}

		internal RoundRobinUriCollection(List<LoadBalancedUriEndpoint> addresses, int index)
		{
			if (addresses == null)
			{
				throw new ArgumentNullException("addresses");
			}
			m_Addresses = addresses;
			AddressIndex = index;
		}
	}

	internal sealed class LoadBalancerContext : SPServiceLoadBalancerContext
	{
		private LoadBalancer m_RoundRobinLoadBalancer;

		private LoadBalancedUriEndpoint m_Endpoint;

		private SPServiceLoadBalancerStatus m_Status;

		public override Uri EndpointAddress
		{
			get
			{
				if (m_Endpoint != null)
				{
					return m_Endpoint.Uri;
				}
				return null;
			}
		}

		public override SPServiceLoadBalancerStatus Status
		{
			get
			{
				return m_Status;
			}
			set
			{
				m_Status = value;
			}
		}

		internal LoadBalancedUriEndpoint Endpoint => m_Endpoint;

		internal LoadBalancerContext(LoadBalancer loadBalancer, LoadBalancedUriEndpoint endpoint)
		{
			if (loadBalancer == null)
			{
				throw new ArgumentNullException("loadBalancer");
			}
			if (endpoint == null)
			{
				throw new ArgumentNullException("endpoint");
			}
			m_RoundRobinLoadBalancer = loadBalancer;
			m_Endpoint = endpoint;
		}

		public override void EndOperation()
		{
			m_RoundRobinLoadBalancer.EndOperation(this);
		}
	}

	internal class LoadBalancedUriEndpoint
	{
		private Uri m_Uri;

		private long m_FailureExpirationDateTimeInTicks;

		internal Uri Uri
		{
			get
			{
				return m_Uri;
			}
			set
			{
				m_Uri = value;
			}
		}

		internal SPServiceLoadBalancerStatus Status
		{
			get
			{
				SPServiceLoadBalancerStatus result = SPServiceLoadBalancerStatus.Failed;
				if (0 == m_FailureExpirationDateTimeInTicks || DateTime.UtcNow.Ticks > m_FailureExpirationDateTimeInTicks)
				{
					result = SPServiceLoadBalancerStatus.Succeeded;
				}
				return result;
			}
		}

		internal LoadBalancedUriEndpoint(Uri uri)
		{
			if (null == uri)
			{
				throw new ArgumentNullException("uri");
			}
			m_Uri = uri;
		}

		internal void Update(SPServiceLoadBalancerStatus status)
		{
			if (status == SPServiceLoadBalancerStatus.Succeeded)
			{
				m_FailureExpirationDateTimeInTicks = 0L;
			}
			else if (SPServiceLoadBalancerStatus.Failed == status)
			{
				m_FailureExpirationDateTimeInTicks = DateTime.UtcNow.Ticks + ExpireFailedAddressInterval.Ticks;
			}
		}
	}

	private RoundRobinUriCollection m_RoundRobinUriCollection;

	private object m_WriterLock = new object();

	internal static TimeSpan ExpireFailedAddressInterval => new TimeSpan(0, 10, 0);

	internal IEnumerable<Uri> Endpoints => base.EndpointAddresses;

	internal LoadBalancer()
	{
	}

	internal LoadBalancer(Uri serviceAddress)
		: base(serviceAddress)
	{
	}

	public override SPServiceLoadBalancerContext BeginOperation()
	{
		if (m_RoundRobinUriCollection == null)
		{
			lock (m_WriterLock)
			{
				if (m_RoundRobinUriCollection == null)
				{
					List<LoadBalancedUriEndpoint> endpoints = GetEndpoints(EndpointAddresses);
					Random random = new Random();
					int index = random.Next(endpoints.Count);
					m_RoundRobinUriCollection = new RoundRobinUriCollection(endpoints, index);
				}
			}
		}
		LoadBalancedUriEndpoint nextOnlineAddress = GetNextOnlineAddress();
		if (nextOnlineAddress == null)
		{
			throw new InvalidOperationException(ResourceHelper.GetString(LocStringId.NoEndpointsFound));
		}
		return new LoadBalancerContext(this, nextOnlineAddress);
	}

	protected override void OnEndpointAddressesChanged(object sender, EventArgs e)
	{
		base.OnEndpointAddressesChanged(sender, e);
		if (m_RoundRobinUriCollection != null)
		{
			Update(EndpointAddresses);
		}
	}

	internal void EndOperation(LoadBalancerContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.Endpoint != null && (context.Status == SPServiceLoadBalancerStatus.Succeeded || CanMarkFailedEndPoint()))
		{
			context.Endpoint.Update(context.Status);
		}
	}

	public string ToString(string format, IFormatProvider formatProvider)
	{
		return this.ToFixedTraceString(format, "Load Balancer", formatProvider);
	}

	private LoadBalancedUriEndpoint GetNextOnlineAddress()
	{
		RoundRobinUriCollection roundRobinUriCollection = m_RoundRobinUriCollection;
		List<LoadBalancedUriEndpoint> addresses = roundRobinUriCollection.Addresses;
		int num = roundRobinUriCollection.AddressIndex;
		if (addresses.Count == 0)
		{
			return null;
		}
		int num2 = ((addresses.Count < num) ? addresses.Count : num);
		do
		{
			num++;
			if (addresses.Count <= num)
			{
				num = 0;
			}
		}
		while (addresses[num].Status != SPServiceLoadBalancerStatus.Succeeded && num != num2);
		if (num2 == num && addresses[num].Status != SPServiceLoadBalancerStatus.Succeeded)
		{
			num++;
			if (addresses.Count <= num)
			{
				num = 0;
			}
		}
		roundRobinUriCollection.AddressIndex = num;
		return roundRobinUriCollection.Addresses[num];
	}

	private void Update(IEnumerable<Uri> addresses)
	{
		if (addresses == null)
		{
			throw new ArgumentNullException("addresses");
		}
		lock (m_WriterLock)
		{
			ICollection<Uri> collection = addresses as ICollection<Uri>;
			if (collection == null && addresses != null)
			{
				collection = new List<Uri>(addresses);
			}
			List<LoadBalancedUriEndpoint> addresses2 = m_RoundRobinUriCollection.Addresses;
			if (addresses2 != null && collection != null && collection.Count == addresses2.Count)
			{
				bool flag = false;
				int num = 0;
				foreach (Uri address in addresses)
				{
					LoadBalancedUriEndpoint loadBalancedUriEndpoint = Find(addresses2, address);
					if (loadBalancedUriEndpoint == null)
					{
						flag = true;
						break;
					}
					num++;
				}
				if (!flag && num == addresses2.Count)
				{
					return;
				}
			}
			RoundRobinUriCollection roundRobinUriCollection = new RoundRobinUriCollection(GetEndpointsWithStatus(addresses), m_RoundRobinUriCollection.AddressIndex);
			m_RoundRobinUriCollection = roundRobinUriCollection;
		}
	}

	private List<LoadBalancedUriEndpoint> GetEndpoints(IEnumerable<Uri> applicationAddresses)
	{
		List<LoadBalancedUriEndpoint> list = new List<LoadBalancedUriEndpoint>();
		foreach (Uri applicationAddress in applicationAddresses)
		{
			LoadBalancedUriEndpoint item = new LoadBalancedUriEndpoint(applicationAddress);
			list.Add(item);
		}
		return list;
	}

	private List<LoadBalancedUriEndpoint> GetEndpointsWithStatus(IEnumerable<Uri> applicationAddresses)
	{
		List<LoadBalancedUriEndpoint> addresses = m_RoundRobinUriCollection.Addresses;
		List<LoadBalancedUriEndpoint> list = new List<LoadBalancedUriEndpoint>();
		foreach (Uri applicationAddress in applicationAddresses)
		{
			LoadBalancedUriEndpoint loadBalancedUriEndpoint = Find(addresses, applicationAddress);
			if (loadBalancedUriEndpoint == null)
			{
				list.Add(new LoadBalancedUriEndpoint(applicationAddress));
			}
			else
			{
				list.Add(loadBalancedUriEndpoint);
			}
		}
		return list;
	}

	private LoadBalancedUriEndpoint Find(List<LoadBalancedUriEndpoint> addresses, Uri uri)
	{
		foreach (LoadBalancedUriEndpoint address in addresses)
		{
			if (address.Uri.Equals(uri))
			{
				return address;
			}
		}
		return null;
	}

	private bool CanMarkFailedEndPoint()
	{
		List<LoadBalancedUriEndpoint> addresses = m_RoundRobinUriCollection.Addresses;
		int num = 0;
		foreach (LoadBalancedUriEndpoint item in addresses)
		{
			if (item.Status == SPServiceLoadBalancerStatus.Failed)
			{
				num++;
			}
		}
		if (num + 1 < addresses.Count)
		{
			return true;
		}
		return false;
	}
}
