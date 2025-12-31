using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Microfeed;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "FCRE", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal class FeedCacheRetrievalEntity : IExtensibleDataObject
{
	internal enum LookupColleagues
	{
		DoNotLookupColleagues,
		LookupColleagues
	}

	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember(Name = "a", EmitDefaultValue = false)]
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity Entity { get; set; }

	[DataMember(Name = "b", EmitDefaultValue = false)]
	internal string EntityId { get; set; }

	[DataMember(Name = "c", EmitDefaultValue = false)]
	internal MicrofeedLookupUserProfile LookupBy { get; set; }

	[DataMember(Name = "d", EmitDefaultValue = false)]
	internal Guid PartitionID { get; set; }

	[DataMember(Name = "e", EmitDefaultValue = false)]
	internal bool DoNotResolveColleagues { get; set; }

	internal FeedCacheRetrievalEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntity targetEntity)
	{
		if (targetEntity == null)
		{
			throw new ArgumentNullException("targetEntity");
		}
		Entity = targetEntity;
		PartitionID = targetEntity.PartitionID;
	}

	internal FeedCacheRetrievalEntity(string id, MicrofeedLookupUserProfile lookup, Guid partition)
	{
		if (string.IsNullOrWhiteSpace(id))
		{
			throw new ArgumentNullException("id");
		}
		EntityId = id;
		LookupBy = lookup;
		PartitionID = partition;
	}

	internal FeedCacheRetrievalEntity(MicroBlogEntity mbEntity, LookupColleagues lookupColleagues = LookupColleagues.LookupColleagues)
	{
		if (mbEntity == null)
		{
			throw new ArgumentNullException("mbEntity");
		}
		Entity = null;
		if (!MicroBlogEntity.IsNullOrPlaceholder(mbEntity) && lookupColleagues == LookupColleagues.DoNotLookupColleagues)
		{
			Entity = mbEntity.FeedCacheEntity();
		}
		EntityId = mbEntity.AccountName;
		LookupBy = ((!(mbEntity.AccountName == mbEntity.Email)) ? MicrofeedLookupUserProfile.ByAccountName : MicrofeedLookupUserProfile.ByEmail);
		if (mbEntity.PartitionID == Guid.Empty)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier);
		}
		PartitionID = mbEntity.PartitionID;
		if (lookupColleagues == LookupColleagues.DoNotLookupColleagues)
		{
			DoNotResolveColleagues = true;
		}
	}
}
