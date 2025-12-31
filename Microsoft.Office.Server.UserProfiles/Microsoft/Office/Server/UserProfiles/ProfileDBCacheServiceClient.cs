using System;
using System.Collections.Generic;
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
internal class ProfileDBCacheServiceClient : Microsoft.Office.Server.UserProfiles.MossClientBase<Microsoft.Office.Server.UserProfiles.IProfileDBCacheService>, IDisposable
{
	protected override bool RequireDelegation => false;

	public ProfileDBCacheServiceClient(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, SPServiceLoadBalancer loadBalancer)
		: base(proxy, loadBalancer)
	{
	}

	protected override void ExecuteOnChannel(string operationName, CodeBlock codeBlock)
	{
		try
		{
			base.ExecuteOnChannel(operationName, codeBlock);
		}
		catch (FaultException<Microsoft.Office.Server.UserProfiles.Cache.InputFault> ex)
		{
			ULS.SendTraceTag(1702115428u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception occured in ExecuteOnChannel: {0}", ex);
			throw new UserProfileException(ex.Detail.FailureDetail, ex);
		}
		catch (FaultException<Microsoft.Office.Server.UserProfiles.Cache.ConfigurationFault> ex2)
		{
			ULS.SendTraceTag(1702115429u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception occured in ExecuteOnChannel: {0}", ex2);
			throw new UserProfileException(ex2.Detail.FailureDetail, ex2);
		}
		catch (FaultException<Microsoft.Office.Server.UserProfiles.Cache.UnknownFault> ex3)
		{
			ULS.SendTraceTag(1702115430u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception occured in ExecuteOnChannel: {0}", ex3);
			throw new UserProfileException(ex3.Detail.FailureDetail, ex3);
		}
		catch (FaultException<Microsoft.Office.Server.UserProfiles.Cache.UserProfileFault> ex4)
		{
			ULS.SendTraceTag(1702115431u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception occured in ExecuteOnChannel: {0}", ex4);
			throw new UserProfileException(ex4.Detail.FailureDetail, ex4);
		}
	}

	internal List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetUserData(Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria searchCriteria)
	{
		using (new SPMonitoredScope("ProfileDBCacheServiceClient.GetUserData"))
		{
			try
			{
				Microsoft.Office.Server.UserProfiles.Cache.StreamedData<List<Microsoft.Office.Server.UserProfiles.Cache.UserData>> tempUserDataStream = null;
				ULS.SendTraceTag(2402147u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileDBCache_WCFLogging::Begin ProfileDBCacheServiceClient.GetUserData.ExecuteOnChannel");
				ExecuteOnChannel("GetUserData", delegate(Microsoft.Office.Server.UserProfiles.IProfileDBCacheService channel)
				{
					tempUserDataStream = channel.GetUserData(searchCriteria);
				});
				ULS.SendTraceTag(2402176u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileDBCache_WCFLogging::End ProfileDBCacheServiceClient.GetUserData.ExecuteOnChannel");
				return tempUserDataStream.Deserialize();
			}
			catch (Exception ex)
			{
				throw new UserProfileApplicationNotAvailableException("UserProfileDBCache_WCFLogging :: ProfileDBCacheServiceClient.GetUserData threw exception: " + ex.Message, ex);
			}
		}
	}

	internal List<Microsoft.Office.Server.UserProfiles.Cache.UserMembershipData> GetMemberships(Microsoft.Office.Server.UserProfiles.Cache.UserMembershipSearchCriteria searchCriteria)
	{
		throw new NotImplementedException();
	}

	internal List<Microsoft.Office.Server.UserProfiles.Cache.MemberGroupData> GetMemberGroupData(Microsoft.Office.Server.UserProfiles.Cache.MemberGroupSearchCriteria searchCriteria)
	{
		throw new NotImplementedException();
	}

	protected override string VirtualPath()
	{
		return "ProfileDBCacheService.svc";
	}

	public new void Dispose()
	{
		base.Dispose();
		GC.SuppressFinalize(this);
	}
}
