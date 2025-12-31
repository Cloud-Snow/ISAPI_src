using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.MSSITLB;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides the base class for all Enterprise Search content sources.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ContentSource
{
	private int id;

	private bool systemCreated;

	private string name;

	private string tag;

	private Schedule fullSchedule;

	private Schedule incSchedule;

	private ContentSourceCollection parent;

	private StartAddressCollection startSeeds;

	private string[] allowedProtocols;

	private bool onlyVirtualServersAllowed;

	private DateTime lastRefresh;

	private CrawlStatus crawlStatus;

	private ContinuousCrawlStatus continuousCrawlStatus;

	private DateTime crawlStarted;

	private DateTime crawlCompleted;

	private int crawlPriority;

	private int refreshCrawls;

	private int deleteCount;

	private int errorCount;

	private int levelHighErrorCount;

	private int levelImportantRecurringErrorCount;

	private int levelHighRecurringErrorCount;

	private int successCount;

	private int warningCount;

	private int levelHighTotalCount;

	private int levelImportantTotalCount;

	private static char[] invalidNameChars = new char[1] { '"' };

	private static readonly TimeSpan GauranteedFreshInterval = new TimeSpan(0, 0, 5);

	internal string[] AllowedProtocols
	{
		get
		{
			return allowedProtocols;
		}
		set
		{
			allowedProtocols = value;
		}
	}

	internal bool OnlyVirtualServersAllowed
	{
		get
		{
			return onlyVirtualServersAllowed;
		}
		set
		{
			onlyVirtualServersAllowed = value;
		}
	}

	public int DeleteCount
	{
		get
		{
			RefreshIfNeeded();
			return deleteCount;
		}
	}

	public int ErrorCount
	{
		get
		{
			RefreshIfNeeded();
			return errorCount;
		}
	}

	public int LevelHighErrorCount
	{
		get
		{
			RefreshIfNeeded();
			return levelHighErrorCount;
		}
	}

	public int LevelImportantRecurringErrorCount
	{
		get
		{
			RefreshIfNeeded();
			return levelImportantRecurringErrorCount;
		}
	}

	public int LevelHighRecurringErrorCount
	{
		get
		{
			RefreshIfNeeded();
			return levelHighRecurringErrorCount;
		}
	}

	public int SuccessCount
	{
		get
		{
			RefreshIfNeeded();
			return successCount;
		}
	}

	public int WarningCount
	{
		get
		{
			RefreshIfNeeded();
			return warningCount;
		}
	}

	public int LevelHighTotalCount
	{
		get
		{
			RefreshIfNeeded();
			return levelHighTotalCount;
		}
	}

	public int LevelImportantTotalCount
	{
		get
		{
			RefreshIfNeeded();
			return levelImportantTotalCount;
		}
	}

	/// <summary>Gets the content source collection containing the content source.</summary>
	/// <returns>The collection of <see cref="T:Microsoft.Office.Server.Search.Administration.ContentSource" /> objects that contain the content source.</returns>
	public ContentSourceCollection Parent => parent;

	/// <summary>Gets the collection of start addresses for a content source.</summary>
	/// <returns>The collection object that represents the start addresses for the content source.</returns>
	public StartAddressCollection StartAddresses => startSeeds;

	/// <summary>Gets the identifier for a content source.</summary>
	/// <returns>A 32-bit integer that identifies the content source.</returns>
	public int Id => id;

	internal bool SystemCreated => systemCreated;

	/// <summary>Gets or sets the URL for the page to modify the settings for a custom content source.</summary>
	/// <returns>A string containing the URL.</returns>
	public string Tag
	{
		get
		{
			return tag;
		}
		set
		{
			ThrowIfSystemCreated();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Tag", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, 1024);
			tag = value;
		}
	}

	/// <summary>Gets or sets the name for the content source.</summary>
	/// <returns>A string that contains the name.</returns>
	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			ThrowIfSystemCreated();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, 255);
			if (string.Compare(name, value, StringComparison.CurrentCultureIgnoreCase) != 0 && parent.Exists(value))
			{
				ULS.SendTraceTag(1684812910u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Content Source {0} already exists.", value);
				throw new ArgumentException("Name", string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectAlreadyExistsExceptionMessage), new object[1] { value }));
			}
			name = value;
		}
	}

	/// <summary>Gets or sets a content source's schedule of full crawls.</summary>
	/// <returns>The full crawl schedule for the content source.</returns>
	public Schedule FullCrawlSchedule
	{
		get
		{
			return fullSchedule;
		}
		set
		{
			fullSchedule = value;
		}
	}

	/// <summary>Gets or sets a content source's schedule of incremental crawls.</summary>
	/// <returns>The incremental crawl schedule for the content source.</returns>
	public Schedule IncrementalCrawlSchedule
	{
		get
		{
			return incSchedule;
		}
		set
		{
			incSchedule = value;
		}
	}

	/// <summary>Gets information about a content source's crawl status.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlStatus" /> enumeration describing the content source's crawl status.</returns>
	public CrawlStatus CrawlStatus
	{
		get
		{
			RefreshIfNeeded();
			return crawlStatus;
		}
	}

	public ContinuousCrawlStatus ContinuousCrawlStatus
	{
		get
		{
			RefreshIfNeeded();
			return continuousCrawlStatus;
		}
	}

	/// <summary>Gets the start time of the last crawl.</summary>
	/// <returns>The start date and time value of the last completed crawl.</returns>
	public DateTime CrawlStarted
	{
		get
		{
			RefreshIfNeeded();
			return crawlStarted;
		}
	}

	/// <summary>Gets the time of the last completed crawl of a content source.</summary>
	/// <returns>The date and time value of the completed last crawl.</returns>
	public DateTime CrawlCompleted
	{
		get
		{
			RefreshIfNeeded();
			return crawlCompleted;
		}
	}

	public CrawlPriority CrawlPriority
	{
		get
		{
			return (CrawlPriority)crawlPriority;
		}
		set
		{
			crawlPriority = (int)value;
		}
	}

	public RefreshCrawls RefreshCrawls
	{
		get
		{
			return (RefreshCrawls)refreshCrawls;
		}
		set
		{
			refreshCrawls = (int)value;
		}
	}

	public abstract ContentSourceType Type { get; }

	private void RefreshIfNeeded()
	{
		if ((DateTime.Now - lastRefresh).CompareTo(GauranteedFreshInterval) > 0)
		{
			ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.RefreshContentSource(Id);
			SetDynamicProps(dynamicProps);
			lastRefresh = DateTime.Now;
		}
	}

	private void SetDynamicProps(ContentSourceDynamicPropsInternal csi)
	{
		crawlStatus = (CrawlStatus)csi.crawlStatus;
		continuousCrawlStatus = (ContinuousCrawlStatus)csi.continuousCrawlStatus;
		crawlStarted = csi.crawlStarted;
		crawlCompleted = csi.crawlCompleted;
		deleteCount = csi.deleteCount;
		errorCount = csi.errorCount;
		levelHighErrorCount = csi.levelHighErrorCount;
		levelImportantRecurringErrorCount = csi.levelImportantRecurringErrorCount;
		levelHighRecurringErrorCount = csi.levelHighRecurringErrorCount;
		successCount = csi.successCount;
		warningCount = csi.warningCount;
		levelHighTotalCount = csi.levelHighTotalCount;
		levelImportantTotalCount = csi.levelImportantTotalCount;
	}

	protected ContentSource()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.   Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.ContentSource" /> class.  Do not use this method to create a content source. Instead, use the <see cref="M:Microsoft.Office.Server.Search.Administration.ContentSourceCollection.Create" /> method of the <see cref="T:Microsoft.Office.Server.Search.Administration.ContentSourceCollection" /> class.</summary>
	/// <param name="parent">This member is reserved for internal use and is not intended to be used directly from your code.</param>
	/// <param name="name">This member is reserved for internal use and is not intended to be used directly from your code.</param>
	protected internal ContentSource(ContentSourceCollection parent, string name)
	{
		id = 0;
		systemCreated = false;
		tag = "";
		startSeeds = new StartAddressCollection(this);
		fullSchedule = null;
		incSchedule = null;
		crawlStatus = CrawlStatus.Idle;
		continuousCrawlStatus = ContinuousCrawlStatus.Idle;
		crawlStarted = DateTime.MaxValue;
		crawlCompleted = DateTime.MaxValue;
		this.parent = parent;
		Name = name;
		crawlPriority = 1;
		refreshCrawls = 1;
	}

	internal void RestoreState(Microsoft.Office.Server.Search.Internal.Administration.ContentSourceInternal settings)
	{
		id = settings.id;
		systemCreated = settings.systemCreated;
		tag = settings.metadata;
		name = settings.name;
		startSeeds.RestoreState(settings.startAddresses);
		fullSchedule = Schedule.GetSchedule(Parent.Parent.SearchApplication, settings.fullCrawlTrigger, settings.fullScheduleDescription, settings.nextFullCrawlStart);
		incSchedule = Schedule.GetSchedule(Parent.Parent.SearchApplication, settings.incCrawlTrigger, settings.incScheduleDescription, settings.nextIncCrawlStart);
		crawlStatus = (CrawlStatus)settings.dynamic.crawlStatus;
		continuousCrawlStatus = (ContinuousCrawlStatus)settings.dynamic.continuousCrawlStatus;
		crawlStarted = settings.dynamic.crawlStarted;
		crawlCompleted = settings.dynamic.crawlCompleted;
		deleteCount = settings.dynamic.deleteCount;
		errorCount = settings.dynamic.errorCount;
		levelHighErrorCount = settings.dynamic.levelHighErrorCount;
		levelImportantRecurringErrorCount = settings.dynamic.levelImportantRecurringErrorCount;
		levelHighRecurringErrorCount = settings.dynamic.levelHighRecurringErrorCount;
		successCount = settings.dynamic.successCount;
		warningCount = settings.dynamic.warningCount;
		levelHighTotalCount = settings.dynamic.levelHighTotalCount;
		levelImportantTotalCount = settings.dynamic.levelImportantTotalCount;
		lastRefresh = DateTime.Now;
		crawlPriority = settings.crawlPriority;
		refreshCrawls = settings.refreshCrawls;
	}

	internal void SetId(int csid)
	{
		id = csid;
	}

	internal void ThrowIfSystemCreated()
	{
		if (systemCreated)
		{
			ULS.SendTraceTag(1684812909u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Tried to modify a system created content source {0}.", Id);
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ModifyReadOnlyContentSource));
		}
	}

	/// <summary>Starts a full crawl of the content source.</summary>
	public void StartFullCrawl()
	{
		ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.StartCrawl(Id, 0);
		SetDynamicProps(dynamicProps);
	}

	public virtual void SetProperty(string propertyName, object value)
	{
		ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.SetProperty(Id, propertyName, value);
		SetDynamicProps(dynamicProps);
	}

	public object GetProperty(string propertyName)
	{
		return Parent.Parent.SearchApplication.SearchApi.GetProperty(Id, propertyName);
	}

	/// <summary>Starts an incremental crawl of the content source.</summary>
	public void StartIncrementalCrawl()
	{
		ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.StartCrawl(Id, 1);
		SetDynamicProps(dynamicProps);
	}

	/// <summary>Stops the crawl of a content source.</summary>
	public void StopCrawl()
	{
		ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.StopCrawl(Id);
		SetDynamicProps(dynamicProps);
	}

	/// <summary>Pauses an active crawl for the content source.</summary>
	public void PauseCrawl()
	{
		ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.PauseCrawl(Id);
		SetDynamicProps(dynamicProps);
	}

	/// <summary>Resumes a paused crawl for the content source.</summary>
	public void ResumeCrawl()
	{
		ContentSourceDynamicPropsInternal dynamicProps = Parent.Parent.SearchApplication.SearchApi.ResumeCrawl(Id);
		SetDynamicProps(dynamicProps);
	}

	/// <summary>Deletes the content source.</summary>
	public void Delete()
	{
		ThrowIfSystemCreated();
		if (ContinuousCrawlStatus != ContinuousCrawlStatus.Idle && CrawlStatus != CrawlStatus.Idle)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ModifyCrawlingContentSource));
		}
		Parent.Remove(this);
	}

	/// <summary>Updates a content source with the specified changes.</summary>
	public virtual void Update()
	{
	}

	public void UpdatePartitionNameOfStartAddresses()
	{
		IContentSource iContentSourceById = Parent.Parent.SearchApplication.SearchApi.GetIContentSourceById(Id);
		foreach (IStartAddress startAddress in iContentSourceById.StartAddresses)
		{
			Parent.Parent.SearchApplication.SearchApi.SetPartitionNameOfStartAddress(startAddress);
		}
	}
}
