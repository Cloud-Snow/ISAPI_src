using System;
using System.Collections.Generic;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;

[DataContract]
internal sealed class PraiseItem : PraisePost, IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem>
{
	private class PraiseItemPropertyNames
	{
		public const string Id = "Id";

		public const string SenderAccountName = "Sender";

		public const string RecipientsAccountNames = "Recipients";

		public const string PostDate = "PostDate";

		public const string LikesList = "Likes";

		public const string Visible = "Visible";
	}

	[DataMember]
	[JsonProperty(PropertyName = "Id")]
	public Guid Id { get; set; }

	[DataMember]
	[JsonProperty(PropertyName = "Sender")]
	public string SenderAccountName { get; set; }

	[DataMember]
	[JsonProperty(PropertyName = "Recipients")]
	public IEnumerable<string> RecipientsAccountNames { get; set; }

	[DataMember]
	[JsonConverter(typeof(Microsoft.Office.Server.Search.DelveApi.Utils.IsoDateTimeConverter))]
	[JsonProperty(PropertyName = "PostDate")]
	public DateTime PostDate { get; set; }

	[DataMember]
	[JsonProperty(PropertyName = "Likes", DefaultValueHandling = DefaultValueHandling.Include)]
	public IList<string> Likes { get; set; }

	[DataMember]
	[JsonProperty(PropertyName = "Visible")]
	public bool Visible { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
