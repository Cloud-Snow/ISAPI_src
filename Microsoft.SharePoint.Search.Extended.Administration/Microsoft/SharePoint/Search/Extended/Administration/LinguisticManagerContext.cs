using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class LinguisticManagerContext : IDisposable
{
	private ServiceLocator<LinguisticManagerService> locator;

	public static string DefaultServiceEndpointName => "linguisticManagerClient";

	public LinguisticManagerContext()
	{
		locator = new ServiceLocator<LinguisticManagerService>(DefaultServiceEndpointName);
	}

	public LinguisticManagerContext(string clientEndpointName)
	{
		locator = new ServiceLocator<LinguisticManagerService>(clientEndpointName);
	}

	public LinguisticManagerContext(Configuration config)
	{
		locator = new ServiceLocator<LinguisticManagerService>(config, DefaultServiceEndpointName);
	}

	public LinguisticManagerContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<LinguisticManagerService>(config, endPointName);
	}

	public LinguisticManagerContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<LinguisticManagerService>(configFile, endPointName);
	}

	public LinguisticType GetType(string fullName)
	{
		ServiceClient<ServiceLocator<LinguisticManagerService>, LinguisticManagerService> serviceClient = new ServiceClient<ServiceLocator<LinguisticManagerService>, LinguisticManagerService>(locator);
		return serviceClient.interceptor.Execute(() => locator.Service.GetType(fullName));
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
