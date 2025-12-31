using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Content;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ContentContext : IDisposable
{
	private ServiceLocator<ContentCollectionService> locator;

	private CollectionManagementOperations collectionManagement;

	public static string DefaultServiceEndpointName => "contentCollectionClient";

	private CollectionManagementOperations CollectionManagement
	{
		get
		{
			if (collectionManagement == null)
			{
				collectionManagement = new CollectionManagementTemplate(locator);
			}
			return collectionManagement;
		}
	}

	public ContentCollectionCollection Collections => new ContentCollectionCollectionImpl(CollectionManagement);

	public PipelineCollection Pipelines => new PipelineCollectionImpl(CollectionManagement);

	public ContentContext()
	{
		locator = new ServiceLocator<ContentCollectionService>(DefaultServiceEndpointName);
	}

	public ContentContext(string clientEndpointName)
	{
		locator = new ServiceLocator<ContentCollectionService>(clientEndpointName);
	}

	public ContentContext(Configuration config)
	{
		locator = new ServiceLocator<ContentCollectionService>(config, DefaultServiceEndpointName);
	}

	public ContentContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<ContentCollectionService>(config, endPointName);
	}

	public ContentContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<ContentCollectionService>(configFile, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
