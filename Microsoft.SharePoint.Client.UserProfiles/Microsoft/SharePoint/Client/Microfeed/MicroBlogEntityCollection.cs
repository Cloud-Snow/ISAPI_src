using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicroBlogEntityCollection", ValueObject = true, ServerTypeId = "{16bac8fd-fcae-4318-9463-b0e29c630a48}")]
public class MicroBlogEntityCollection : ClientValueObjectCollection<MicroBlogEntity>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{16bac8fd-fcae-4318-9463-b0e29c630a48}";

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
