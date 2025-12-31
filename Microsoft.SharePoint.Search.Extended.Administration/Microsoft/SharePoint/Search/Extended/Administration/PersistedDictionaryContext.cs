using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Store;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Store;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PersistedDictionaryContext : IDisposable
{
	private ServiceLocator<PersistedDictionaryService> locator;

	private PersistedDictionaryCollection persistedDictionaries;

	public static string DefaultServiceEndpointName => "persistedDictionaryClient";

	public PersistedDictionaryCollection PersistedDictionaries
	{
		get
		{
			if (persistedDictionaries == null)
			{
				persistedDictionaries = new PersistedDictionaryCollectionImpl(locator);
			}
			return persistedDictionaries;
		}
	}

	public PersistedDictionaryContext()
	{
		locator = new ServiceLocator<PersistedDictionaryService>(DefaultServiceEndpointName);
	}

	public PersistedDictionaryContext(string clientEndpointName)
	{
		locator = new ServiceLocator<PersistedDictionaryService>(clientEndpointName);
	}

	public PersistedDictionaryContext(Configuration config)
	{
		locator = new ServiceLocator<PersistedDictionaryService>(config, DefaultServiceEndpointName);
	}

	public PersistedDictionaryContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<PersistedDictionaryService>(config, endPointName);
	}

	public PersistedDictionaryContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<PersistedDictionaryService>(configFile, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
