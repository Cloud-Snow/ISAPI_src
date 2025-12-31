using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.FollowResult", ValueObject = true, ServerTypeId = "{39498102-06db-49bc-9df7-d8e91ad10adf}")]
public class FollowResult : ClientValueObject
{
	private FollowedItem m_item;

	private FollowResultType m_resultType;

	[Remote]
	public FollowedItem Item
	{
		get
		{
			return m_item;
		}
		set
		{
			m_item = value;
		}
	}

	[Remote]
	public FollowResultType ResultType
	{
		get
		{
			return m_resultType;
		}
		set
		{
			m_resultType = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{39498102-06db-49bc-9df7-d8e91ad10adf}";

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
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Item");
		DataConvert.WriteValueToXmlElement(writer, Item, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResultType");
		DataConvert.WriteValueToXmlElement(writer, ResultType, serializationContext);
		writer.WriteEndElement();
		base.WriteToXml(writer, serializationContext);
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "Item":
			flag = true;
			reader.ReadName();
			m_item = reader.Read<FollowedItem>();
			break;
		case "ResultType":
			flag = true;
			reader.ReadName();
			m_resultType = reader.ReadEnum<FollowResultType>();
			break;
		}
		return flag;
	}
}
