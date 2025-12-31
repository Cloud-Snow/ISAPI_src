using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.Follow;

[DataContract]
public sealed class FollowRequest
{
	[DataMember(Name = "WebId")]
	public Guid WebId { get; set; }

	[DataMember(Name = "SiteId")]
	public Guid SiteId { get; set; }

	[DataMember(Name = "DocLibId")]
	public Guid DocLibId { get; set; }

	[DataMember(Name = "FileId")]
	public Guid FileId { get; set; }
}
