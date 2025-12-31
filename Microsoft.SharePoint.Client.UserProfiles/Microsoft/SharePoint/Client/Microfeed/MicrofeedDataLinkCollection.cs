using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedDataLinkCollection", ValueObject = true, ServerTypeId = "{a78ae3ca-ba3f-4844-a8b5-f54736d479e8}")]
public sealed class MicrofeedDataLinkCollection : ClientValueObjectCollection<MicrofeedDataLink>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{a78ae3ca-ba3f-4844-a8b5-f54736d479e8}";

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
