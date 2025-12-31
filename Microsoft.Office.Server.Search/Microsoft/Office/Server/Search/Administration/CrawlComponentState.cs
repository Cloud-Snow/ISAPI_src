namespace Microsoft.Office.Server.Search.Administration;

public enum CrawlComponentState
{
	/// <summary />
	Uninitialized = 0,
	/// <summary />
	Ready = 1,
	/// <summary />
	Disabled = 3,
	/// <summary />
	Remount = 4,
	/// <summary />
	Inactive = 5,
	/// <summary />
	DisableForRemove = 6
}
