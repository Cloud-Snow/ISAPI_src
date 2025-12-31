using System;
using System.Configuration;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Infrastructure;

internal sealed class ChannelInvokeSettings
{
	internal Configuration ClientConfiguration { get; set; }

	internal Func<Uri, Uri> EndpointAddressModifier { get; set; }

	internal SPServiceLoadBalancer ServiceLoadBalancer { get; set; }

	internal bool RequireDelegation { get; set; }

	internal ChannelInvokeSettings(Configuration clientConfiguration, SPServiceLoadBalancer serviceLoadBalancer)
	{
		if (clientConfiguration == null)
		{
			throw new ArgumentNullException("clientConfiguration");
		}
		if (serviceLoadBalancer == null)
		{
			throw new ArgumentNullException("serviceLoadBalancer");
		}
		ClientConfiguration = clientConfiguration;
		ServiceLoadBalancer = serviceLoadBalancer;
		EndpointAddressModifier = (Uri eam) => eam;
		RequireDelegation = true;
	}

	internal Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings ShallowCopy()
	{
		return (Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings)MemberwiseClone();
	}
}
