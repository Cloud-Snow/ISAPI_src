using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema.ExchangeMailbox;

[DataContract]
public class ExchangeFolder : IExtensibleDataObject, IVerifiable
{
	[DataMember(EmitDefaultValue = false, IsRequired = true)]
	public string Id { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string Path { get; set; }

	ExtensionDataObject IExtensibleDataObject.ExtensionData { get; set; }

	public virtual void Initialize()
	{
	}

	public virtual void Validate()
	{
		if (string.IsNullOrEmpty(Id))
		{
			throw new ExpectedValueException("ExchangeFolder", "Id");
		}
	}

	[OnDeserializing]
	private void OnDeserializing(StreamingContext context)
	{
		Initialize();
	}
}
