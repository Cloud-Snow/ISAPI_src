using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.UserProfiles.Cache;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "FCCR", Namespace = "http://Microsoft/Office/Server/FeedyCache")]
internal class FeedCacheConsolidatedResults
{
	[DataMember(Name = "TO", EmitDefaultValue = false)]
	internal DateTime? OldestProcessed;

	[DataMember(Name = "TN", EmitDefaultValue = false)]
	internal DateTime? NewestProcessed;

	[DataMember(Name = "EC", EmitDefaultValue = false)]
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection ConsolidatedFeed = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();

	[DataMember(Name = "P", EmitDefaultValue = false)]
	internal List<Microsoft.Office.Server.UserProfiles.Cache.UserData> Participants = new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();

	internal List<Microsoft.Office.Server.UserProfiles.Cache.UserData> followedColleagues = new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();

	[DataMember(Name = "T", EmitDefaultValue = false)]
	internal List<Guid?> FollowedTags = new List<Guid?>();

	[DataMember(Name = "S", EmitDefaultValue = false)]
	internal List<string> SocialGraph = new List<string>();

	[DataMember(Name = "FC", EmitDefaultValue = false)]
	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair> FollowedCounts = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair>();

	internal bool Incomplete;

	private void TrackOldest(DateTime time)
	{
		if (!OldestProcessed.HasValue)
		{
			OldestProcessed = time;
		}
		else if (OldestProcessed > time)
		{
			OldestProcessed = time;
		}
	}

	private void TrackNewest(DateTime time)
	{
		if (!NewestProcessed.HasValue)
		{
			NewestProcessed = time;
		}
		else if (NewestProcessed < time)
		{
			NewestProcessed = time;
		}
	}

	internal void TrackTimeRange(DateTime time)
	{
		TrackOldest(time);
		TrackNewest(time);
	}
}
