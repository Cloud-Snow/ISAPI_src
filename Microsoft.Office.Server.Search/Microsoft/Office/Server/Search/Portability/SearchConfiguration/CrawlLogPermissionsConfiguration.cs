using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability.Helpers;

namespace Microsoft.Office.Server.Search.Portability.SearchConfiguration;

[DataContract]
internal sealed class CrawlLogPermissionsConfiguration : Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration
{
	[DataMember]
	private List<string> AllowedUsers { get; set; }

	public CrawlLogPermissionsConfiguration(List<string> allowedUsers)
	{
		AllowedUsers = allowedUsers;
	}

	public void Import(Microsoft.Office.Server.Search.Portability.Helpers.ISearchConfigurationPortabilityContext searchConfigurationPortabilityContext, SearchObjectOwner configurationOwner)
	{
		searchConfigurationPortabilityContext.SearchAdminServiceApplication.UpdateCrawlLogPrincipal(configurationOwner.SPSiteSubscriptionId, AllowedUsers, new List<string>());
	}

	public bool IsEquivalentConfiguration(Microsoft.Office.Server.Search.Portability.SearchConfiguration.ISearchConfiguration other)
	{
		if (other is Microsoft.Office.Server.Search.Portability.SearchConfiguration.CrawlLogPermissionsConfiguration crawlLogPermissionsConfiguration)
		{
			return !AllowedUsers.Except(crawlLogPermissionsConfiguration.AllowedUsers).Any();
		}
		return false;
	}

	public int GetConfigurationEqivalenceConsistentHash()
	{
		return AllowedUsers.Aggregate(0, (int i, string allowedUser) => i ^ allowedUser.GetHashCode());
	}
}
