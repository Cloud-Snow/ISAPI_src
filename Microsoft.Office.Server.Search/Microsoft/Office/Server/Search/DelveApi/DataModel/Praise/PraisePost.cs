using System.Runtime.Serialization;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;

[DataContract]
public class PraisePost
{
	protected class PraisePostPropertyNames
	{
		public const string BadgeId = "BadgeId";

		public const string Message = "Message";
	}

	[DataMember]
	[JsonProperty(PropertyName = "BadgeId", DefaultValueHandling = DefaultValueHandling.Include)]
	public int? BadgeId { get; set; }

	[DataMember]
	[JsonProperty(PropertyName = "Message")]
	public string Message { get; set; }
}
