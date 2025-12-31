using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

public sealed class SerializationContext
{
	private ClientRuntimeContext m_context;

	private Dictionary<long, ObjectPath> m_paths = new Dictionary<long, ObjectPath>();

	private List<StreamInfo> m_streams;

	internal ClientRuntimeContext Context => m_context;

	internal List<StreamInfo> Streams => m_streams;

	internal Dictionary<long, ObjectPath> Paths => m_paths;

	internal SerializationContext(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
	}

	public void AddClientObject(ClientObject obj)
	{
		if (obj.Path != null)
		{
			AddObjectPath(obj.Path);
		}
	}

	public void AddObjectPath(ObjectPath path)
	{
		m_paths[path.Id] = path;
	}

	internal void AddStream(StreamInfo stream)
	{
		if (stream != null)
		{
			if (m_streams == null)
			{
				m_streams = new List<StreamInfo>();
			}
			m_streams.Add(stream);
		}
	}

	internal void MergeFrom(SerializationContext context)
	{
		foreach (KeyValuePair<long, ObjectPath> path in context.Paths)
		{
			AddObjectPath(path.Value);
		}
		if (context.Streams == null)
		{
			return;
		}
		foreach (StreamInfo stream in context.Streams)
		{
			AddStream(stream);
		}
	}
}
