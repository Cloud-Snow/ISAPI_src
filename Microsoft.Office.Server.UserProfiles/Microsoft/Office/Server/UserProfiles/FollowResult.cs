using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "39498102-06DB-49BC-9DF7-D8E91AD10ADF", ValueObject = true)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class FollowResult
{
	[ClientCallableProperty]
	public FollowResultType ResultType { get; set; }

	[ClientCallableProperty]
	public FollowedItem Item { get; set; }

	public FollowResult()
	{
		ResultType = FollowResultType.Unknown;
		Item = null;
	}

	public FollowResult(FollowResultType type, FollowedItem item)
	{
		ResultType = type;
		Item = item;
	}

	internal static Microsoft.SharePoint.Client.UserProfiles.FollowResult ToClient(FollowResult result)
	{
		Microsoft.SharePoint.Client.UserProfiles.FollowResult followResult = new Microsoft.SharePoint.Client.UserProfiles.FollowResult();
		followResult.ResultType = (Microsoft.SharePoint.Client.UserProfiles.FollowResultType)result.ResultType;
		followResult.Item = FollowedItem.ToClient(result.Item);
		return followResult;
	}

	internal static FollowResult ToServer(Microsoft.SharePoint.Client.UserProfiles.FollowResult result)
	{
		FollowResult followResult = new FollowResult();
		followResult.ResultType = (FollowResultType)result.ResultType;
		followResult.Item = FollowedItem.ToServer(result.Item);
		return followResult;
	}
}
