using System;
using System.Reflection;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.Web.Administration;

namespace Microsoft.SharePoint.Administration;

[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal static class SPIisServerManager
{
	internal delegate bool ApplyChanges(ServerManager serverManager);

	private const int RETRY_COMMIT_LIMIT = 5;

	private const int RETRY_COMMIT_DELAY = 1000;

	internal static void CommitChanges(ApplyChanges applyChanges)
	{
		int num = 0;
		while (true)
		{
			using ServerManager serverManager = new ServerManager();
			try
			{
				if (!applyChanges(serverManager))
				{
					ULS.SendTraceTag(1719154481u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "IIS configuration changes do not need to be committed.");
					break;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1719154482u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "An exception occured while applying IIS configuration changes: {0}", ex.Message);
				throw;
			}
			try
			{
				serverManager.CommitChanges();
				ULS.SendTraceTag(1719154483u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Committed IIS configuration changes.");
				break;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1719154484u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "An exception occured while committing IIS configuration changes: {0}", ex2.Message);
				num++;
				if (num >= 5)
				{
					ULS.SendTraceTag(1719154485u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Reached the retry limit for committing IIS configuration changes, the operation must be rerun.");
					throw;
				}
				Thread.Sleep(1000);
			}
		}
	}
}
