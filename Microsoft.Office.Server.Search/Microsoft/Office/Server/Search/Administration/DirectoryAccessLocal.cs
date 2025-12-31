using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class DirectoryAccessLocal : Microsoft.Office.Server.Search.Administration.DirectoryAccess
{
	private DirectorySession directorySession;

	private int dynamicGroupsLimit;

	internal DirectoryAccessLocal(int dynamicGroupsLimit)
	{
		this.dynamicGroupsLimit = dynamicGroupsLimit;
	}

	internal override void Open(string siteUrl)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPServiceContext context = SPServiceContext.Current ?? SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
			using (new SPServiceContextScope(context))
			{
				directorySession = new DirectorySession();
			}
		});
	}

	internal override Guid GetUserId(string principalName)
	{
		if (directorySession == null)
		{
			throw new InvalidOperationException("Can't get user ID for principal:  No session to federated directory. (Federated directory not available on this machine?)");
		}
		return directorySession.GetDirectoryObjectId("PrincipalName", principalName, DirectoryObjectType.User);
	}

	internal override IEnumerable<Guid> GetMembership(Guid userId, string principalName)
	{
		if (directorySession == null)
		{
			throw new InvalidOperationException("Can't get group memberships for user:  No session to federated directory. (Federated directory not available on this machine?)");
		}
		int limit = dynamicGroupsLimit;
		if (limit < 0)
		{
			limit = int.MaxValue;
		}
		LinkRequestSchema membershipRequestSchema = new LinkRequestSchema
		{
			Name = "Membership",
			IncludeTotalCount = true,
			Count = limit + 1
		};
		UserRequestSchema userRequestSchema = new UserRequestSchema
		{
			Links = { membershipRequestSchema }
		};
		User user = directorySession.GetUser(userId, userRequestSchema);
		if (user == null)
		{
			throw new InternalQueryErrorException(string.Format("DirectoryAccess: Failed to get user object for user ID {0} and user principal name {1}", userId, principalName ?? "(unknown)"));
		}
		ULS.SendTraceTag(5595726u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "DirectoryAccess: Got user object {0} for user principal name {1}", userId, principalName ?? "(unknown)");
		LinkCollection m = user.Membership;
		if (m.Count == limit + 1)
		{
			throw new InternalQueryErrorException($"User {userId} is member of too many unified groups, limit is {limit}");
		}
		bool doTrace = ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx);
		foreach (Link gm in m)
		{
			if (doTrace)
			{
				Group obj = directorySession.GetGroup(gm.TargetObjectId);
				ULS.SendTraceTag(5595727u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "DirectoryAccess: Member of group {0} (group principal name {1})", obj.DisplayName, obj.PrincipalName);
			}
			yield return gm.TargetObjectId;
		}
	}
}
