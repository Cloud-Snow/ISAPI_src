using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal sealed class ActivityCounts
{
	[DataMember]
	public int Likes { get; set; }

	[DataMember]
	public int Views { get; set; }
}
