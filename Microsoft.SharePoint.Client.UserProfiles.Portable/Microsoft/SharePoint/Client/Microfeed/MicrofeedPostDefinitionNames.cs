using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostDefinitionNames", ValueObject = true, ServerTypeId = "{8671ecea-80a2-4c7f-820c-8364e622be51}")]
public sealed class MicrofeedPostDefinitionNames : ClientValueObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{8671ecea-80a2-4c7f-820c-8364e622be51}";

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (serializationContext == null)
		{
			throw new ArgumentNullException("serializationContext");
		}
		base.WriteToXml(writer, serializationContext);
	}
}
