using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostDefinitionNameCollection", ValueObject = true, ServerTypeId = "{99650720-bad2-4d00-80f8-a380fcc9d639}")]
public class MicrofeedPostDefinitionNameCollection : ClientValueObjectCollection<string>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{99650720-bad2-4d00-80f8-a380fcc9d639}";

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
