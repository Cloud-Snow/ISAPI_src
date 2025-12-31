using System.Runtime.Serialization;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "EC", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal sealed class FeedCacheEntityTypeCountPair
{
	[DataMember(Name = "ET", EmitDefaultValue = false)]
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntityType EntityType { get; set; }

	[DataMember(Name = "C", EmitDefaultValue = false)]
	internal int Count { get; set; }

	internal FeedCacheEntityTypeCountPair(Microsoft.Office.Server.FeedCache.FeedCacheEntityType entityType, int count)
	{
		EntityType = entityType;
		Count = count;
	}
}
