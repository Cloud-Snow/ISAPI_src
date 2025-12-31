using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a gatherer crawl mapping.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrawlMapping
{
	private CrawlMappingCollection parent;

	private Uri source;

	private Uri target;

	/// <summary>Gets the source URI for a crawl mapping.</summary>
	/// <returns>The URI for the crawl mapping source.</returns>
	public Uri Source => source;

	/// <summary>Gets the target URI for a crawl mapping.</summary>
	/// <returns>The URI for the crawl mapping target.</returns>
	public Uri Target => target;

	internal CrawlMapping(CrawlMappingCollection parent, string source, string target)
	{
		this.parent = parent;
		this.source = new Uri(source);
		this.target = new Uri(target);
	}

	/// <summary>Deletes the crawl mapping.</summary>
	public void Delete()
	{
		parent.Remove(this);
	}
}
