using System.Runtime.Serialization;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "E9FC287A-1508-4d29-B69F-1806FB0C916D", ValueObject = true)]
[DataContract]
public class HashTag
{
	[DataMember]
	private string _tag;

	[DataMember]
	private uint _count;

	[ClientCallableProperty(SetProperty = false)]
	public string Name => _tag;

	[ClientCallableProperty(SetProperty = false)]
	public uint UseCount => _count;

	internal HashTag(string tag, uint count)
	{
		_tag = tag;
		_count = count;
	}
}
