using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Linguistics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class EntityExtractorContext : LinguisticContext, IDisposable
{
	private ServiceLocator<TermEntityExtractorService> locator;

	private TermEntityExtractorCollection termEntityExtractors;

	public static string DefaultServiceEndpointName => "termEntityExtractorClient";

	public TermEntityExtractorCollection TermEntityExtractors
	{
		get
		{
			if (termEntityExtractors == null)
			{
				termEntityExtractors = new TermEntityExtractorCollectionImpl(locator);
			}
			return termEntityExtractors;
		}
	}

	public EntityExtractorContext()
	{
		locator = new ServiceLocator<TermEntityExtractorService>(DefaultServiceEndpointName);
	}

	public EntityExtractorContext(string clientEndpointName)
	{
		locator = new ServiceLocator<TermEntityExtractorService>(clientEndpointName);
	}

	public EntityExtractorContext(Configuration config)
	{
		locator = new ServiceLocator<TermEntityExtractorService>(config, DefaultServiceEndpointName);
	}

	public EntityExtractorContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<TermEntityExtractorService>(config, endPointName);
	}

	public EntityExtractorContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<TermEntityExtractorService>(configFile, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
