using System;
using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Groups;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public sealed class SPIsPredicate : IsPredicate
{
	public SPIsPredicate(Microsoft.Office.CompliancePolicy.PolicyEvaluation.Property property, List<string> entries)
		: base(property, ConvertUserInfo(property, entries))
	{
	}

	private static List<string> ConvertUserInfo(Microsoft.Office.CompliancePolicy.PolicyEvaluation.Property property, List<string> entries)
	{
		if (property.Name.Equals("Item.SharedBy"))
		{
			return ConvertToUPN(entries);
		}
		return entries;
	}

	private static List<string> ConvertToUPN(List<string> entries)
	{
		List<string> list = new List<string>(entries.Count);
		try
		{
			DirectorySession directorySession = new DirectorySession(DirectorySessionOptions.ForceAppOnlyAuthentication);
			foreach (string entry in entries)
			{
				if (Guid.TryParse(entry, out var result))
				{
					User user;
					RequestStatus requestStatus = directorySession.TryGetUser(result, out user);
					if (requestStatus.RequestFailures == null || requestStatus.RequestFailures.Count == 0)
					{
						list.Add(user.PrincipalName);
						continue;
					}
					ULS.SendTraceTag(8425883u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "session.TryGetUser failed in SPIsPredicate.ConvertToUPN for user: {0}", result.ToString());
				}
				else
				{
					ULS.SendTraceTag(8425884u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Malformatted AAD user Id in SPIsPredicate.ConvertToUPN: {0}", entry);
				}
			}
		}
		catch (FederatedDirectoryException ex)
		{
			ULS.SendTraceTag(8425885u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Exception in SPIsPredicate.ConvertToUPN: {0}", ex.ToString());
		}
		return list;
	}

	public static string Test(SPUser spUser)
	{
		string text = "unknown";
		try
		{
			ULS.SendTraceTag(8425886u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "TestHook: Current user login name in claim format: {0}", spUser.LoginName);
			string text2 = SPClaimEncodingManager.DecodeClaim(spUser.LoginName).Value;
			ULS.SendTraceTag(8425887u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "TestHook: Current user claim decoded login name: {0}", text2);
			DirectorySession session = new DirectorySession();
			User user = session.FindUser(spUser);
			if (user != null)
			{
				string text3 = user.Id.ToString();
				ULS.SendTraceTag(8425888u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "TestHook: Current user AAD ID: {0}", text3);
				List<string> list = new List<string>();
				list.Add(text3);
				List<string> entries = list;
				List<string> list2 = ConvertToUPN(entries);
				text = list2[0];
				ULS.SendTraceTag(8425889u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "TestHook: Current user upn: {0}", text);
			}
			else
			{
				ULS.SendTraceTag(8425890u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "TestHook: Can't find current user ID", text);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8425891u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Exception in SPIsPredicate.test: {0}", ex.ToString());
		}
		return text;
	}
}
