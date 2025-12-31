using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security.Log;

namespace Microsoft.Office.DocumentManagement.VideoSets.Internal.LogUtility;

internal class SandboxLog : ILog
{
	void ILog.TraceTag(uint dwTag, UlsTraceLevel logLevel, string formatString, params object[] data)
	{
		ULS.SendTraceTag(dwTag, ULSCat.msoulscatUnknown, (ULSTraceLevel)logLevel, formatString, data);
	}

	bool ILog.DebugAssertTag(uint dwTag, string formatString, params object[] data)
	{
		return false;
	}

	bool ILog.ShipAssertTag(uint dwTag, string formatString, params object[] data)
	{
		return false;
	}
}
