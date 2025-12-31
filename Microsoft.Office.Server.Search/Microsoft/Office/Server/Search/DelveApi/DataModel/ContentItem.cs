using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal class ContentItem : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>
{
	private ulong docId;

	private string id;

	[DataMember]
	[Key]
	public string Id
	{
		get
		{
			return id;
		}
		set
		{
			id = value;
			docId = ulong.Parse(value, CultureInfo.InvariantCulture);
		}
	}

	[DataMember]
	public string Title { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string Summary { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string SiteTitle { get; set; }

	[DataMember]
	public string SiteAddress { get; set; }

	[DataMember]
	[JsonConverter(typeof(StringEnumConverter))]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType ItemType { get; set; }

	[DataMember]
	[JsonConverter(typeof(StringEnumConverter))]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemSource ItemSource { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.PreviewInfo PreviewInfo { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public TimeSpan? MediaDuration { get; set; }

	[DataMember]
	public string Address { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string RedirectAddress { get; set; }

	[DataMember(Name = "LastModified")]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public DateTime UtcLastModified => LastModified.UtcDateTime;

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public bool? LikedByMe { get; set; }

	[DataMember]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityCounts Counts { get; set; }

	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public List<string> Tags { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.Activity Tidbit { get; set; }

	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public DateTimeOffset? FavoritedAt { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty> Properties { get; set; }

	[IgnoreDataMember]
	[JsonIgnore]
	internal Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityData InternalActivityData { get; set; }

	[IgnoreDataMember]
	[JsonIgnore]
	internal ulong DocId
	{
		get
		{
			return docId;
		}
		set
		{
			docId = value;
			id = value.ToString(CultureInfo.InvariantCulture);
		}
	}

	[IgnoreDataMember]
	[JsonIgnore]
	internal DateTimeOffset LastModified { get; set; }

	public ContentItem()
	{
		DocId = docId;
	}

	public ContentItem(ulong docId)
	{
		DocId = docId;
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
