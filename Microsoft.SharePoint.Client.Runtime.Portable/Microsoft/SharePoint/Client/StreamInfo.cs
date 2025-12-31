using System;
using System.IO;

namespace Microsoft.SharePoint.Client;

internal class StreamInfo
{
	private string m_id;

	private Stream m_stream;

	public string Id => m_id;

	public Stream Stream => m_stream;

	public StreamInfo(string streamId, Stream stream)
	{
		if (string.IsNullOrEmpty(streamId))
		{
			throw new ArgumentNullException("streamId");
		}
		if (stream == null)
		{
			throw new ArgumentNullException("stream");
		}
		if (stream.Length < 0)
		{
			throw ClientUtility.CreateArgumentException("stream");
		}
		m_id = streamId;
		m_stream = stream;
	}
}
