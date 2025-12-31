using System.Collections;
using System.Threading;

namespace Microsoft.Office.Server.Search.Administration;

internal class BufferQueue
{
	private const int BuffSize = 16384;

	private Queue m_queue = new Queue();

	private ManualResetEvent m_NotEmpty = new ManualResetEvent(initialState: false);

	public int Count => m_queue.Count;

	public BufferQueue(int n)
	{
		for (int i = 0; i < n; i++)
		{
			Put(new Microsoft.Office.Server.Search.Administration.FileBuffer(16384));
		}
	}

	public void Put(Microsoft.Office.Server.Search.Administration.FileBuffer buff)
	{
		lock (m_queue.SyncRoot)
		{
			m_queue.Enqueue(buff);
			m_NotEmpty.Set();
		}
	}

	public Microsoft.Office.Server.Search.Administration.FileBuffer Get(int timeout)
	{
		if (!m_NotEmpty.WaitOne(timeout, exitContext: false))
		{
			return null;
		}
		Microsoft.Office.Server.Search.Administration.FileBuffer result;
		lock (m_queue.SyncRoot)
		{
			result = (Microsoft.Office.Server.Search.Administration.FileBuffer)m_queue.Dequeue();
			if (m_queue.Count == 0)
			{
				m_NotEmpty.Reset();
			}
		}
		return result;
	}
}
