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
public sealed class SpellCheckerContext : LinguisticContext, IDisposable
{
	private ServiceLocator<SpellCheckerService> locator;

	private SpellCheckerCollection spellCheckers;

	public static string DefaultServiceEndpointName => "spellCheckerClient";

	public SpellCheckerCollection SpellCheckers
	{
		get
		{
			if (spellCheckers == null)
			{
				spellCheckers = new SpellCheckerCollectionImpl(locator);
			}
			return spellCheckers;
		}
	}

	public SpellCheckerContext()
	{
		locator = new ServiceLocator<SpellCheckerService>(DefaultServiceEndpointName);
	}

	public SpellCheckerContext(string clientEndpointName)
	{
		locator = new ServiceLocator<SpellCheckerService>(clientEndpointName);
	}

	public SpellCheckerContext(Configuration config)
	{
		locator = new ServiceLocator<SpellCheckerService>(config, DefaultServiceEndpointName);
	}

	public SpellCheckerContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<SpellCheckerService>(config, endPointName);
	}

	public SpellCheckerContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<SpellCheckerService>(configFile, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
