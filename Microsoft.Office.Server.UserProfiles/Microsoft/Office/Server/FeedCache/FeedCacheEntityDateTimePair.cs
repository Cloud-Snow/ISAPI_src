using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "EDT", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal sealed class FeedCacheEntityDateTimePair
{
	[DataMember(Name = "E", EmitDefaultValue = false)]
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity Entity { get; set; }

	[DataMember(Name = "D", EmitDefaultValue = false)]
	internal DateTime DateTime { get; set; }

	internal FeedCacheEntityDateTimePair(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, DateTime dateTime)
	{
		Entity = entity;
		DateTime = dateTime;
	}

	public override bool Equals(object obj)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair feedCacheEntityDateTimePair = obj as Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair;
		if (obj == null)
		{
			return false;
		}
		return Entity.Equals(feedCacheEntityDateTimePair.Entity);
	}

	public override int GetHashCode()
	{
		return base.GetHashCode();
	}
}
