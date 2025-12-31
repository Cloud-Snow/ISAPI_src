using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal sealed class Activity
{
	[DataMember]
	[JsonConverter(typeof(StringEnumConverter))]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ActivityType Type { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public int Count { get; set; }

	[DataMember(Name = "Timestamp")]
	public DateTime UtcTimestamp => Timestamp.UtcDateTime;

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.User User { get; set; }

	[IgnoreDataMember]
	[JsonIgnore]
	internal DateTimeOffset Timestamp { get; set; }
}
