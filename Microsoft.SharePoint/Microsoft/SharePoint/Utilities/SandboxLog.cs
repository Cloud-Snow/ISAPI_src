using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security.Log;

namespace Microsoft.SharePoint.Utilities;

internal class SandboxLog : ILog
{
	public bool DebugAssertTag(uint tag, string formatString, params object[] args)
	{
		ULS.SendTraceTag(tag, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, formatString, args);
		return true;
	}

	public bool ShipAssertTag(uint tag, string formatString, params object[] args)
	{
		ULS.SendTraceTag(tag, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, formatString, args);
		return true;
	}

	public void TraceTag(uint tag, UlsTraceLevel level, string formatString, params object[] args)
	{
		ULS.SendTraceTag(tag, ULSCat.msoulscat_Csi_General, (ULSTraceLevel)level, formatString, args);
	}
}
