using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Deployment;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Deployment;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class DeploymentContext : IDisposable
{
	private ServiceLocator<DeploymentService> locator;

	private Deployer deployer;

	public static string DefaultServiceEndpointName => "deployerClient";

	public Deployer Deployer
	{
		get
		{
			if (deployer == null)
			{
				deployer = new DeployerImpl(locator);
			}
			return deployer;
		}
	}

	public DeploymentContext()
	{
		locator = new ServiceLocator<DeploymentService>(DefaultServiceEndpointName);
	}

	public DeploymentContext(string clientEndpointName)
	{
		locator = new ServiceLocator<DeploymentService>(clientEndpointName);
	}

	public DeploymentContext(Configuration config)
	{
		locator = new ServiceLocator<DeploymentService>(config, DefaultServiceEndpointName);
	}

	public DeploymentContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<DeploymentService>(config, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
