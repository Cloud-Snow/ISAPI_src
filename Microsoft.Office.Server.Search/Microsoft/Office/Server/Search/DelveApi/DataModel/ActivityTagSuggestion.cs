using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal class ActivityTagSuggestion
{
	[DataMember]
	public string Key { get; set; }

	[DataMember]
	public long Length { get; set; }

	[DataMember]
	public double Score { get; set; }

	[DataMember]
	public long Start { get; set; }

	[DataMember]
	public string Value { get; set; }
}
