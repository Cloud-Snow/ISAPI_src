using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostCollection", ValueObject = true, ServerTypeId = "{e67f3b82-33dc-4065-b876-e99e6fe672b4}")]
public class MicrofeedPostCollection : ClientValueObjectCollection<MicrofeedPost>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{e67f3b82-33dc-4065-b876-e99e6fe672b4}";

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
