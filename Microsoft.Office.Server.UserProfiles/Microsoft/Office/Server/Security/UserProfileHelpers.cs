using System;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Security;

internal static class UserProfileHelpers
{
	internal static SPServiceContext GetServiceContextFromUri(Uri context)
	{
		if (null == context)
		{
			string text = "Parameter context inside GetServiceContextFromUri() is null.";
			object[] data = new object[1] { text };
			ULS.SendTraceTag(1156252u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", data);
			throw new ArgumentNullException("context");
		}
		ULS.SendTraceTag(1156253u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetServiceContextFromUri Context Url:{0}", context.ToString());
		SPSite sPSite = null;
		SPServiceContext result = null;
		try
		{
			using (sPSite = new SPSite(context.OriginalString))
			{
				result = SPServiceContext.GetContext(sPSite);
			}
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(1156254u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Could not create the site from the context");
		}
		return result;
	}
}
