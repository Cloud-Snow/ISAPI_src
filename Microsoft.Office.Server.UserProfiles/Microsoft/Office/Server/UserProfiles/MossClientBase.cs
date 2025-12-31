using System;
using System.Collections.Generic;
using System.Configuration;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Configuration;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("D5C48B4A-7963-4f62-8F49-34836C27499D")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal abstract class MossClientBase<TChannel> : IDisposable where TChannel : class
{
	protected delegate void CodeBlock(TChannel channel);

	private readonly SPServiceLoadBalancer loadBalancer;

	private readonly Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy;

	private SPServiceLoadBalancerContext loadBalancerContext;

	private TChannel serviceChannel = null;

	private static object syncObject = new object();

	private static Dictionary<string, ChannelFactory<TChannel>> factories = new Dictionary<string, ChannelFactory<TChannel>>();

	private static Dictionary<Guid, Microsoft.Office.Server.Infrastructure.ChannelInvoke<TChannel>> channelInvokers = new Dictionary<Guid, Microsoft.Office.Server.Infrastructure.ChannelInvoke<TChannel>>();

	protected virtual bool RequireDelegation => true;

	private TChannel Channel
	{
		get
		{
			if (serviceChannel == null)
			{
				string absoluteUri = loadBalancerContext.EndpointAddress.AbsoluteUri;
				absoluteUri = absoluteUri.Replace("ProfileService.svc", VirtualPath());
				EndpointAddress address = new EndpointAddress(new Uri(absoluteUri));
				string endpointConfigurationName = GetEndpointConfigurationName(loadBalancerContext.EndpointAddress);
				ChannelFactory<TChannel> channelFactory = GetChannelFactory(endpointConfigurationName);
				if (RequireDelegation)
				{
					serviceChannel = channelFactory.CreateChannelActingAsLoggedOnUser(address);
				}
				else
				{
					serviceChannel = channelFactory.CreateChannelAsProcess(address);
				}
				((ICommunicationObject)serviceChannel).Open();
			}
			return serviceChannel;
		}
	}

	internal MossClientBase(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, SPServiceLoadBalancer loadBalancer)
	{
		this.loadBalancer = loadBalancer;
		userProfileApplicationProxy = proxy;
	}

	protected virtual void ExecuteOnChannel(string operationName, CodeBlock codeBlock)
	{
		ExecuteOnChannelWithRetries(operationName, codeBlock.Invoke);
	}

	private static string GetEndpointConfigurationName(Uri address)
	{
		if (address.Scheme == Uri.UriSchemeHttp)
		{
			return "http";
		}
		if (address.Scheme == Uri.UriSchemeHttps)
		{
			return "https";
		}
		throw new NotSupportedException("Unsupported endpoint address");
	}

	private ChannelFactory<TChannel> GetChannelFactory(string endpointConfigurationName)
	{
		ChannelFactory<TChannel> value = null;
		string key = endpointConfigurationName + userProfileApplicationProxy.Id.ToString();
		if (!factories.TryGetValue(key, out value))
		{
			using (new SPLoggingLockTag(6420195u, syncObject))
			{
				if (!factories.TryGetValue(key, out value))
				{
					Configuration clientConfiguration = userProfileApplicationProxy.ClientConfiguration;
					value = new ConfigurationChannelFactory<TChannel>(endpointConfigurationName, clientConfiguration, null);
					value.ConfigureCredentials(SPServiceAuthenticationMode.Claims);
					factories.Add(key, value);
				}
			}
		}
		return value;
	}

	private void ExecuteOnChannelWithRetries(string operationName, Action<TChannel> codeBlock)
	{
		Guid id = userProfileApplicationProxy.Id;
		Microsoft.Office.Server.Infrastructure.ChannelInvoke<TChannel> value = null;
		if (!channelInvokers.TryGetValue(id, out value))
		{
			using (new SPLoggingLockTag(6420224u, syncObject))
			{
				if (!channelInvokers.TryGetValue(id, out value))
				{
					Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings channelInvokeSettings = new Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings(userProfileApplicationProxy.ClientConfiguration, loadBalancer);
					value = new Microsoft.Office.Server.Infrastructure.ChannelInvoke<TChannel>(channelInvokeSettings);
					channelInvokers.Add(id, value);
				}
			}
		}
		Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings channelInvokeSettings2 = value.Settings.ShallowCopy();
		channelInvokeSettings2.EndpointAddressModifier = delegate(Uri eam)
		{
			string uriString = eam.AbsoluteUri.Replace("ProfileService.svc", VirtualPath());
			return new Uri(uriString);
		};
		channelInvokeSettings2.RequireDelegation = RequireDelegation;
		value.ExecuteOnChannel(operationName, codeBlock, channelInvokeSettings2);
	}

	protected abstract string VirtualPath();

	public void Dispose()
	{
		if (serviceChannel != null)
		{
			if (((ICommunicationObject)serviceChannel).State == CommunicationState.Opened)
			{
				try
				{
					((ICommunicationObject)serviceChannel).Close();
					serviceChannel = null;
				}
				catch (CommunicationException)
				{
					((ICommunicationObject)serviceChannel).Abort();
				}
			}
			else
			{
				((ICommunicationObject)serviceChannel).Abort();
			}
		}
		if (loadBalancerContext != null)
		{
			loadBalancerContext.EndOperation();
			loadBalancerContext = null;
		}
		GC.SuppressFinalize(this);
	}
}
