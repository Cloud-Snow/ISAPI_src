using System;
using System.Collections.Generic;
using System.DirectoryServices;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

public class SpoDsSearcher : ISpoDsSearcher
{
	private readonly DirectorySearcher searcher = new DirectorySearcher();

	private string onPremiseSecurityIdentifierPropertyName;

	private string windowsLiveNetIdPropertyName;

	private string objectSidPropertyName;

	public int SetOnPremiseSecurityIdentifierPropertyName(string propertyName)
	{
		onPremiseSecurityIdentifierPropertyName = propertyName;
		return searcher.PropertiesToLoad.Add(propertyName);
	}

	public string GetOnPremiseSecurityIdentifierPropertyName()
	{
		return onPremiseSecurityIdentifierPropertyName;
	}

	public int SetWindowsLiveNetIdPropertyName(string propertyName)
	{
		windowsLiveNetIdPropertyName = propertyName;
		return searcher.PropertiesToLoad.Add(propertyName);
	}

	public int SetObjectSidPropertyName(string propertyName)
	{
		objectSidPropertyName = propertyName;
		return searcher.PropertiesToLoad.Add(propertyName);
	}

	public void SetQuery(string query)
	{
		searcher.SearchRoot = new DirectoryEntry(query);
	}

	public void SetFilter(string filter)
	{
		searcher.Filter = filter;
	}

	public IEnumerable<ISpoDsSearchResult> Execute()
	{
		if (string.IsNullOrEmpty(onPremiseSecurityIdentifierPropertyName))
		{
			throw new InvalidOperationException("The OnPremiseSecurityIdentifierPropertyName must be set prior to running execute");
		}
		if (string.IsNullOrEmpty(windowsLiveNetIdPropertyName))
		{
			throw new InvalidOperationException("The WindowsLiveNetIdPropertyName must be set prior to running execute");
		}
		if (string.IsNullOrEmpty(objectSidPropertyName))
		{
			throw new InvalidOperationException("The ObjectSidPropertyName must be set prior to running execute");
		}
		SearchResultCollection results = searcher.FindAll();
		foreach (SearchResult result in results)
		{
			yield return new SpoDsSearchResult(result.Properties)
			{
				OnPremiseSecurityIdentifierPropertyName = onPremiseSecurityIdentifierPropertyName,
				WindowsLiveNetIdPropertyName = windowsLiveNetIdPropertyName,
				ObjectSidPropertyName = objectSidPropertyName
			};
		}
	}
}
