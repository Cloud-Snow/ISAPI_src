using System;
using System.IO;

namespace Microsoft.SharePoint.Client;

internal class AttachmentStreamFromServer : ReadonlyWrapStream
{
	private ClientRuntimeContext m_context;

	private string m_streamId;

	private Stream m_underlyingStream;

	protected override Stream UnderlyingStream
	{
		get
		{
			if (m_underlyingStream == null)
			{
				m_underlyingStream = m_context.GetStreamAndRemoveFromContext(m_streamId);
			}
			return m_underlyingStream;
		}
	}

	internal AttachmentStreamFromServer(ClientRuntimeContext context, string streamId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (string.IsNullOrEmpty(streamId))
		{
			throw new ArgumentNullException("streamId");
		}
		m_context = context;
		m_streamId = streamId;
	}
}
