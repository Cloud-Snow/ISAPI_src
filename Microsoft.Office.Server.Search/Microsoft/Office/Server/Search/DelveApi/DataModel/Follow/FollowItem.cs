using System;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.Follow;

[DataContract]
internal sealed class FollowItem : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem>
{
	[DataMember(Name = "ResourceId")]
	public string ResourceId { get; set; }

	[DataMember(Name = "ResourceType")]
	public string ResourceType { get; set; }

	[DataMember(Name = "ResourceTitle")]
	public string ResourceTitle { get; set; }

	[DataMember(Name = "AppUsed")]
	public string AppUsed { get; set; }

	[DataMember(Name = "Device")]
	public string Device { get; set; }

	[DataMember(Name = "IsFollowed")]
	public bool IsFollowed { get; set; }

	[DataMember(Name = "Timestamp")]
	public string Timestamp { get; set; }

	[DataMember(Name = "Id")]
	public Guid Id { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		if (version >= 1 && version < 1)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem followItem = new Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem();
			followItem.ResourceId = ResourceId;
			followItem.ResourceType = ResourceType;
			followItem.ResourceTitle = ResourceTitle;
			followItem.AppUsed = AppUsed;
			followItem.Device = Device;
			followItem.IsFollowed = IsFollowed;
			followItem.Timestamp = Timestamp;
			followItem.Id = Id;
			return followItem;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
