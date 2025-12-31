using System;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public abstract class ClientAction
{
	private long m_id;

	private ObjectPath m_objectPath;

	private string m_name;

	public long Id => m_id;

	public ObjectPath Path => m_objectPath;

	public string Name => m_name;

	protected ClientAction(ObjectPath objectPath, string name)
	{
		m_objectPath = objectPath;
		m_name = name;
		m_id = ClientRequest.NextSequenceId;
	}

	internal abstract void WriteToXml(XmlWriter writer, SerializationContext serializationContext);

	internal static void CheckActionParameterInContext(ClientRuntimeContext context, object value)
	{
		if (context != null && value != null && value is ClientObject { Context: not null } clientObject && clientObject.Context != context)
		{
			throw new InvalidOperationException(Resources.GetString("NotSameClientContext"));
		}
	}

	internal static void CheckActionParametersInContext(ClientRuntimeContext context, object[] values)
	{
		if (context != null && values != null && values.Length > 0)
		{
			for (int i = 0; i < values.Length; i++)
			{
				CheckActionParameterInContext(context, values[i]);
			}
		}
	}
}
