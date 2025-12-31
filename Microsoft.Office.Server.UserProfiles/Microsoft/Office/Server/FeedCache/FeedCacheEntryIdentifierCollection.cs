using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "PI", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal sealed class FeedCacheEntryIdentifierCollection
{
	[DataMember(Name = "E", EmitDefaultValue = false)]
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity Entity { get; set; }

	[DataMember(Name = "I", EmitDefaultValue = false)]
	internal List<string> EntryIdentifiers { get; set; }

	internal FeedCacheEntryIdentifierCollection()
	{
	}

	internal FeedCacheEntryIdentifierCollection(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		Entity = entity;
		EntryIdentifiers = new List<string>();
	}
}
