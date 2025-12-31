using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "CD", Namespace = "http://Microsoft/Office/Server/Microfeed")]
internal class SPMicrofeedContentData : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataObject_value;

	[DataMember(Name = "a")]
	internal Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes DataType { get; set; }

	[DataMember(Name = "b")]
	internal string Name { get; set; }

	[DataMember(Name = "c")]
	internal string StringValue { get; set; }

	[DataMember(Name = "d")]
	internal string Id { get; set; }

	[DataMember(Name = "e", EmitDefaultValue = false)]
	internal SPMicrofeedDataLinkTypes DataLinkType { get; set; }

	[DataMember(Name = "f", EmitDefaultValue = false)]
	internal Guid UniqueId { get; set; }

	[DataMember(Name = "g", EmitDefaultValue = false)]
	internal int Index { get; set; }

	[DataMember(Name = "h", EmitDefaultValue = false)]
	internal string PlaceHolderName { get; set; }

	[DataMember(Name = "i", EmitDefaultValue = false)]
	internal string AccountName { get; set; }

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataObject_value;
		}
		set
		{
			extensionDataObject_value = value;
		}
	}

	internal SPMicrofeedContentData(SPMicrofeedDataLink dataLink)
	{
		PlaceHolderName = dataLink.PlaceHolderName;
		Name = dataLink.Name;
		StringValue = dataLink.StringValue;
		UniqueId = dataLink.UniqueId;
		DataLinkType = dataLink.DataLinkType;
		AccountName = dataLink.AccountName;
		DataType = Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes.DataLink;
	}

	internal SPMicrofeedContentData(string stringValue)
	{
		StringValue = stringValue;
		DataType = Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes.ContentUri;
	}
}
