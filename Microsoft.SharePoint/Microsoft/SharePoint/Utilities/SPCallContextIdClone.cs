using System;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal static class SPCallContextIdClone
{
	[ThreadStatic]
	private static Guid s_id;

	internal static Guid Value => s_id;

	internal static void Clone(SPCallContextId context)
	{
		try
		{
			if (context == null || Guid.Empty.Equals(context.Value))
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(7115161u, ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Verbose, "Not cloning the user code context because it is null or its value is null.");
				}
				return;
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(7115162u, ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Verbose, "Creating a clone of the user code context whose value is {0}.", context.Value);
			}
			s_id = context.Value;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7115163u, ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Unexpected, "Failed to clone the User code context. Exception will be ignored. Exception: {0}", ex.ToString());
		}
	}

	internal static void Clear()
	{
		s_id = Guid.Empty;
	}
}
