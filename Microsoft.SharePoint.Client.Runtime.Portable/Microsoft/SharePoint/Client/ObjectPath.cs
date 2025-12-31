using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public abstract class ObjectPath
{
	private long m_parentId;

	private long m_id;

	private ClientRuntimeContext m_context;

	private bool? m_serverObjectIsNull;

	private bool m_isValid;

	internal ObjectPath Parent
	{
		get
		{
			if (m_parentId == -1)
			{
				return null;
			}
			return m_context.ObjectPaths[m_parentId];
		}
	}

	internal long Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	internal bool? ServerObjectIsNull
	{
		get
		{
			return m_serverObjectIsNull;
		}
		set
		{
			m_serverObjectIsNull = value;
		}
	}

	internal bool IsValid
	{
		get
		{
			return m_isValid;
		}
		set
		{
			m_isValid = value;
		}
	}

	internal virtual string ObjectName => null;

	internal ObjectPath(ClientRuntimeContext context, ObjectPath parent, bool addToContext)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
		if (parent == null)
		{
			m_parentId = -1L;
		}
		else
		{
			m_parentId = parent.Id;
		}
		m_id = ClientRequest.NextSequenceId;
		if (addToContext)
		{
			context.AddObjectPath(this);
			if (!context.ProcessingResponse)
			{
				ClientActionInstantiateObjectPath clientActionInstantiateObjectPath = new ClientActionInstantiateObjectPath(this);
				context.AddQuery(clientActionInstantiateObjectPath);
				ClientActionInstantiateObjectPathResult obj = new ClientActionInstantiateObjectPathResult(this);
				context.AddQueryIdAndResultObject(clientActionInstantiateObjectPath.Id, obj);
			}
		}
		m_isValid = true;
	}

	internal abstract void WriteToXml(XmlWriter writer, SerializationContext serializationContext);

	internal virtual void Invalidate()
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public void SetPendingReplace()
	{
		m_context.PendingRequest.AddToObjectPathCleanupList(this);
	}
}
