using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CompiledDictionaryContext : IDisposable
{
	private ServiceLocator<CompiledDictionaryService> locator;

	private CompiledDictionaryManager manager;

	public static string DefaultServiceEndpointName => "compiledDictionaryClient";

	public CompiledDictionaryManager Manager
	{
		get
		{
			if (manager == null)
			{
				manager = new CompiledDictionaryManagerImpl(locator);
			}
			return manager;
		}
	}

	public CompiledDictionaryContext()
	{
		locator = new ServiceLocator<CompiledDictionaryService>(DefaultServiceEndpointName);
	}

	public CompiledDictionaryContext(string clientEndpointName)
	{
		locator = new ServiceLocator<CompiledDictionaryService>(clientEndpointName);
	}

	public CompiledDictionaryContext(Configuration config)
	{
		locator = new ServiceLocator<CompiledDictionaryService>(config, DefaultServiceEndpointName);
	}

	public CompiledDictionaryContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<CompiledDictionaryService>(config, endPointName);
	}

	public CompiledDictionaryContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<CompiledDictionaryService>(configFile, endPointName);
	}

	public CompiledDictionaryManager GetCompiledDictionaryManager()
	{
		return Manager;
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
