using System;
using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Groups;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public sealed class SPIsMemberOfPredicate : IsMemberOfPredicate
{
	public SPIsMemberOfPredicate(Microsoft.Office.CompliancePolicy.PolicyEvaluation.Property property, List<string> entries)
		: base(property, entries)
	{
	}

	public override bool IsMemberOf(string userId, string groupId)
	{
		try
		{
			if (Guid.TryParse(userId, out var result) && Guid.TryParse(groupId, out var result2))
			{
				DirectorySession directorySession = new DirectorySession(DirectorySessionOptions.ForceAppOnlyAuthentication);
				User user;
				RequestStatus requestStatus = directorySession.TryGetUser(result, out user);
				if ((requestStatus.RequestFailures == null || requestStatus.RequestFailures.Count == 0) && user != null)
				{
					return user.IsMemberOf(result2);
				}
				ULS.SendTraceTag(8443467u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "DirectorySession.TryGetUser failed in SPIsMemberOfPredicate.IsMemberOf for user: UserId=[{0}]", userId);
			}
			else
			{
				ULS.SendTraceTag(8443468u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Malformed AAD user Id or group Id in SPIsMemberOfPredicate.IsMemberOf: UserId=[{0}], GroupId=[{1}]", userId, groupId);
			}
		}
		catch (FederatedDirectoryException ex)
		{
			ULS.SendTraceTag(8443469u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Exception in SPIsMemberOfPredicate.IsMemberOf: {0}", ex.ToString());
		}
		return false;
	}

	public void Test(SPUser spUser)
	{
		try
		{
			ULS.SendTraceTag(8443470u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPIsMemberOfPredicate - Test: Current user login name in claim format: {0}", spUser.LoginName);
			string text = SPClaimEncodingManager.DecodeClaim(spUser.LoginName).Value;
			ULS.SendTraceTag(8443471u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPIsMemberOfPredicate - Test: Current user claim decoded login name: {0}", text);
			DirectorySession session = new DirectorySession();
			User user = session.FindUser(spUser);
			if (user != null)
			{
				string text2 = user.Id.ToString();
				ULS.SendTraceTag(8443472u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPIsMemberOfPredicate - Test: Current user AAD ID: {0}", text2);
				string text3 = user.Membership.GetEnumerator().Current.ToString();
				Group obj = session.FindGroup(text3);
				if (obj != null)
				{
					bool flag = IsMemberOf(text2, text3);
					ULS.SendTraceTag(8443473u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPIsMemberOfPredicate - Test: IsMemberOf(true): UserId=[{0}], GroupId=[{1}], Result=[{2}]", text2, text3, flag.ToString());
				}
				else
				{
					ULS.SendTraceTag(8443474u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPIsMemberOfPredicate - Test: couldn't find group info for: UserId=[{0}], GroupId=[{1}]", text2, text3);
				}
				text3 = Guid.NewGuid().ToString();
				bool flag2 = IsMemberOf(text2, text3);
				ULS.SendTraceTag(8443475u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPIsMemberOfPredicate - Test: IsMemberOf(false): UserId=[{0}], GroupId=[{1}], Result=[{2}]", text2, text3, flag2.ToString());
			}
			else
			{
				ULS.SendTraceTag(8443476u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "SPIsMemberOfPredicate - Test: Can't find current user ID");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8443477u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Exception in SPIsMemberOfPredicate.Test: {0}", ex.ToString());
		}
	}
}
