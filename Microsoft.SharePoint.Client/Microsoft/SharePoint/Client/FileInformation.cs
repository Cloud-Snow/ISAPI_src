using System;
using System.IO;

namespace Microsoft.SharePoint.Client;

public sealed class FileInformation : IDisposable
{
	private Stream m_stream;

	private string m_etag;

	public Stream Stream => m_stream;

	public string ETag => m_etag;

	internal FileInformation(Stream stream, string etag)
	{
		m_stream = stream;
		m_etag = etag;
	}

	public void Dispose()
	{
		if (m_stream != null)
		{
			m_stream.Dispose();
			m_stream = null;
		}
	}
}
