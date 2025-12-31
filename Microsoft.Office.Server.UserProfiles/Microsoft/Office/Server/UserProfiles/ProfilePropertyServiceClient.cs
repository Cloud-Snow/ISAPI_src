using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("06625B52-95AC-4c15-954C-E90657A11523")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class ProfilePropertyServiceClient : Microsoft.Office.Server.UserProfiles.MossClientBase<Microsoft.Office.Server.UserProfiles.IProfilePropertyService>, IDisposable
{
	protected override bool RequireDelegation => false;

	public ProfilePropertyServiceClient(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, SPServiceLoadBalancer loadBalancer)
		: base(proxy, loadBalancer)
	{
	}

	protected override void ExecuteOnChannel(string operationName, CodeBlock codeBlock)
	{
		try
		{
			ULS.SendTraceTag(2402179u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileProperty_WCFLogging::Begin ProfilePropertyServiceClient.ExecuteOnChannel");
			base.ExecuteOnChannel(operationName, codeBlock);
			ULS.SendTraceTag(2402180u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileProperty_WCFLogging::End ProfilePropertyServiceClient.ExecuteOnChannel");
		}
		catch (FaultException<Microsoft.Office.Server.UserProfiles.Cache.UnknownFault> ex)
		{
			ULS.SendTraceTag(1701326967u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileProperty_WCFLogging :: ProfilePropertyServiceClient.ExecuteOnChannel Exception occured while connecting to WCF endpoint: {0}", ex);
			throw new UserProfileException(ex.Detail.FailureDetail);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2402181u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileProperty_WCFLogging::Begin ProfilePropertyServiceClient.ExecuteOnChannel threw Exception {0}", ex2);
			throw;
		}
	}

	public Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetProfileProperties()
	{
		Microsoft.Office.Server.UserProfiles.ProfilePropertyData data = null;
		using (new SPMonitoredScope("ProfilePropertyServiceClient.GetProfileProperties"))
		{
			ExecuteOnChannel("GetProfileProperties", delegate(Microsoft.Office.Server.UserProfiles.IProfilePropertyService channel)
			{
				data = channel.GetProfileProperties();
			});
		}
		return data;
	}

	protected override string VirtualPath()
	{
		return "ProfilePropertyService.svc";
	}

	public new void Dispose()
	{
		base.Dispose();
		GC.SuppressFinalize(this);
	}
}
