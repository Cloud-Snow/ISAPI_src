using System;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

internal class DisposableLockBytes : IDisposable
{
	private IClose m_closeableLockBytes;

	public DisposableLockBytes(ILockBytes ilb)
	{
		m_closeableLockBytes = ilb as IClose;
		if (m_closeableLockBytes == null)
		{
			ULS.SendTraceTag(316803u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "input ILockBytes is not closeable.");
		}
	}

	public void Dispose()
	{
		if (m_closeableLockBytes != null)
		{
			m_closeableLockBytes.Close();
		}
		m_closeableLockBytes = null;
	}
}
