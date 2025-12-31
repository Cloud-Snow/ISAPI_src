using System;
using System.ServiceModel;

namespace Microsoft.Office.Server.Search.Query.Ims.LoadBalancer;

internal sealed class ImsClientSettings
{
	public delegate ChannelFactory<Microsoft.Office.Server.Search.Query.IImsService> ChannelFactoryCreator(string endpointConfigurationName);

	internal int ProbeInterval { get; set; }

	internal Guid Id { get; set; }

	internal string ApplicationName { get; set; }

	internal Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager QueryPerformanceCounterManager { get; set; }

	internal bool UseStaticLoadBalancer { get; set; }

	public int DefaultQueryTimeout { get; set; }

	public double ProbeTimeout { get; set; }

	public ChannelFactoryCreator CreateChannelFactory { get; set; }
}
