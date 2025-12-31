using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
public sealed class PersonMru
{
	[DataMember]
	public string Name { get; set; }

	[DataMember]
	public string Email { get; set; }
}
