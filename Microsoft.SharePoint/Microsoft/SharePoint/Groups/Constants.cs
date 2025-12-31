using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Groups;

internal static class Constants
{
	internal static class ReliabilityMonitors
	{
		internal const string JustInTimeAugmentation = "JustInTimeAugmentation";

		internal const string Prefetch = "Prefetch";

		internal const string Search = "Search";

		internal const string Resolve = "Resolve";
	}

	internal const string GroupIdPropertyName = "GroupId";

	internal const char ClaimTupleSeparator = '_';

	internal const string DescriptionKey = "Description";

	internal const string OwnershipClaimValue = "o";

	internal const int LinkRetrievalCount = 1000;

	internal static Dictionary<UserToGroupLinkType, string> LinkTypeToFederatedDirectoryLinkTypeMap = new Dictionary<UserToGroupLinkType, string>
	{
		{
			UserToGroupLinkType.Member,
			"Membership"
		},
		{
			UserToGroupLinkType.Owner,
			"Ownership"
		}
	};

	internal static Dictionary<UserToGroupLinkType, string> LinkTypeToClaimValueMap = new Dictionary<UserToGroupLinkType, string> { 
	{
		UserToGroupLinkType.Owner,
		"o"
	} };

	internal static Dictionary<string, UserToGroupLinkType> ClaimValueToLinkTypeMap = new Dictionary<string, UserToGroupLinkType>(StringComparer.OrdinalIgnoreCase) { 
	{
		"o",
		UserToGroupLinkType.Owner
	} };
}
