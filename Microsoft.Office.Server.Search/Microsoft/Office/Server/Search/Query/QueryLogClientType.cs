namespace Microsoft.Office.Server.Search.Query;

public enum QueryLogClientType
{
	/// <summary />
	ObjectModel = 0,
	/// <summary />
	WebService = 1,
	/// <summary />
	UI = 2,
	/// <summary />
	Custom = 3,
	CSOM = 4,
	RSS = 5,
	Alerts = 6,
	ObjectModelBackwardsCompatible = 7,
	AllResultsQuery = 8,
	PeopleResultsQuery = 9,
	VideoResultsQuery = 10,
	SiteResultsQuery_All = 11,
	SiteResultsQuery_Docs = 12,
	SiteResultsQuery_Sites = 13,
	ContentSearchHigh = 14,
	ContentSearchRegular = 15,
	CatalogItemReuseQuery = 16,
	ContentSearchLow = 17,
	SearchWebPartConfiguration = 18,
	DiscoverySearch = 19,
	DiscoveryDownloadManager = 20,
	DocsSharedWithMe = 21,
	MyTaskSync = 22,
	SEOSiteMapQuery = 23,
	MySiteSecurityTrimmer = 24,
	Monitoring = 25,
	ReportsAndDataResultsQuery = 26,
	InplaceListSearch = 27,
	TrendingTagsQuery = 28,
	QueryBoxSkyDrive = 29,
	QueryBoxSearchLandingPage = 30,
	Unknown = 1000
}
