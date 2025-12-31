using System.Security.Permissions;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a custom content source.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CustomContentSource : ContentSource
{
	private bool followDirs;

	private int maxSiteDepth;

	private int maxPageDepth;

	/// <summary>Gets or sets a Boolean value indicating whether the crawler should include subdirectories in the crawl.</summary>
	/// <returns>true if the crawler should include subdirectories; otherwise, false.</returns>
	public bool FollowDirectories
	{
		get
		{
			return followDirs;
		}
		set
		{
			followDirs = value;
		}
	}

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

	public override ContentSourceType Type => ContentSourceType.Custom;

	internal CustomContentSource(ContentSourceCollection parent, string name)
		: base(parent, name)
	{
		followDirs = true;
		maxSiteDepth = int.MaxValue;
		maxPageDepth = int.MaxValue;
	}

	internal CustomContentSource(ContentSourceCollection parent, Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
		: base(parent, settings.name)
	{
		RestoreState(settings);
	}

	internal new void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		base.RestoreState(settings);
		followDirs = settings.followDirectories;
		maxSiteDepth = settings.siteDepth;
		maxPageDepth = settings.pageDepth;
	}

	public override void SetProperty(string propertyName, object value)
	{
		if (propertyName == "FollowDirectories")
		{
			if (value is bool)
			{
				FollowDirectories = (bool)value;
			}
			else
			{
				if (!(value is int))
				{
					return;
				}
				FollowDirectories = (int)value > 0;
			}
		}
		base.SetProperty(propertyName, value);
	}

	/// <summary>Updates a custom content source with the specified changes.</summary>
	public override void Update()
	{
		base.Parent.Parent.SearchApplication.SearchApi.EditContentSource(base.Id, base.Name, base.Tag, MaxSiteEnumerationDepth, MaxPageEnumerationDepth, FollowDirectories, base.StartAddresses.GetStartSeeds(), (base.FullCrawlSchedule == null) ? null : base.FullCrawlSchedule.GetTriggerBytes(), (base.IncrementalCrawlSchedule == null) ? null : base.IncrementalCrawlSchedule.GetTriggerBytes(), (int)base.CrawlPriority);
	}
}
