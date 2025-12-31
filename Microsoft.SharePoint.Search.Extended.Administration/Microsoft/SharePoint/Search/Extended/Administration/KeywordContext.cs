using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class KeywordContext : IDisposable
{
	private ServiceLocator<KeywordService> locator;

	private SearchSettingGroupCollection searchSettingGroups;

	public static string DefaultServiceEndpointName => "keywordClient";

	public SearchSettingGroupCollection SearchSettingGroups
	{
		get
		{
			if (searchSettingGroups == null)
			{
				searchSettingGroups = new SearchSettingGroupCollectionImplWCF(locator);
			}
			return searchSettingGroups;
		}
	}

	public KeywordContext()
	{
		locator = new ServiceLocator<KeywordService>(DefaultServiceEndpointName);
	}

	public KeywordContext(string clientEndpointName)
	{
		locator = new ServiceLocator<KeywordService>(clientEndpointName);
	}

	public KeywordContext(Configuration config)
	{
		locator = new ServiceLocator<KeywordService>(config, DefaultServiceEndpointName);
	}

	public KeywordContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<KeywordService>(config, endPointName);
	}

	public KeywordContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<KeywordService>(configFile, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
