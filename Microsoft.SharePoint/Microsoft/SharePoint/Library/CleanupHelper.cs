using System;
using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Library;

internal class CleanupHelper
{
	public static object CloseOrDispose(object obj, bool releaseComObject)
	{
		if (obj != null)
		{
			if (obj is IClose close)
			{
				close.Close();
				IClose close2 = null;
			}
			else if (obj is IDisposable disposable)
			{
				disposable.Dispose();
				IDisposable disposable2 = null;
			}
			if (releaseComObject && Marshal.IsComObject(obj))
			{
				Marshal.ReleaseComObject(obj);
			}
			obj = null;
		}
		return null;
	}
}
