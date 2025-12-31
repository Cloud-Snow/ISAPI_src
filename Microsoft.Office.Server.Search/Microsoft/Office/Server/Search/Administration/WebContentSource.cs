using System.Security.Permissions;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a content source for Web content.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class WebContentSource : ContentSource
{
	private int maxSiteDepth;

	private int maxPageDepth;

	private static string[] webProtocols = new string[2] { "http", "https" };

	/// <summary>Gets or sets the number of site hops the crawler can take from the start address to a content item.</summary>
	/// <returns>A 32-bit integer that specifies the maximum number of site hops.</returns>
	public int MaxSiteEnumerationDepth
	{
		get
		{
			return maxSiteDepth;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "MaxSiteEnumerationDepth", 0, int.MaxValue);
			maxSiteDepth = value;
		}
	}

	/// <summary>Gets or sets the number of page hops the crawler can take from the start address to a content item.</summary>
	/// <returns>A 32-bit integer that specifies the maximum number of page hops.</returns>
	public int MaxPageEnumerationDepth
	{
		get
		{
			return maxPageDepth;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "MaxPageEnumerationDepth", 0, int.MaxValue);
			maxPageDepth = value;
		}
	}

	public override ContentSourceType Type => ContentSourceType.Web;

	internal WebContentSource(ContentSourceCollection parent, string name)
		: base(parent, name)
	{
		maxSiteDepth = int.MaxValue;
		maxPageDepth = int.MaxValue;
		base.AllowedProtocols = webProtocols;
	}

	internal WebContentSource(ContentSourceCollection parent, Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
		: base(parent, settings.name)
	{
		RestoreState(settings);
		base.AllowedProtocols = webProtocols;
	}

	internal new void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		base.RestoreState(settings);
		maxSiteDepth = settings.siteDepth;
		maxPageDepth = settings.pageDepth;
	}

	/// <summary>Updates a Web content source with the specified changes.</summary>
	public override void Update()
	{
		base.Parent.Parent.SearchApplication.SearchApi.EditContentSource(base.Id, base.Name, base.Tag, MaxSiteEnumerationDepth, MaxPageEnumerationDepth, followDirectories: false, base.StartAddresses.GetStartSeeds(), (base.FullCrawlSchedule == null) ? null : base.FullCrawlSchedule.GetTriggerBytes(), (base.IncrementalCrawlSchedule == null) ? null : base.IncrementalCrawlSchedule.GetTriggerBytes(), (int)base.CrawlPriority);
	}
}
