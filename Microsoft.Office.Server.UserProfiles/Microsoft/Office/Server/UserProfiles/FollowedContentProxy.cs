using System;
using System.Linq.Expressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.UserProfiles;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class FollowedContentProxy : Microsoft.Office.Server.UserProfiles.IClientAppInterface
{
	private Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase m_appContext;

	protected Microsoft.SharePoint.Client.UserProfiles.FollowedContent m_followedContent;

	protected ClientContext ClientContext => m_appContext.ClientContext;

	protected Microsoft.SharePoint.Client.UserProfiles.FollowedContent FollowedContent
	{
		get
		{
			if (m_followedContent == null)
			{
				m_followedContent = new Microsoft.SharePoint.Client.UserProfiles.FollowedContent(ClientContext);
			}
			return m_followedContent;
		}
	}

	public Uri FollowedDocumentsUrl
	{
		get
		{
			Load(FollowedContent, (Microsoft.SharePoint.Client.UserProfiles.FollowedContent obj) => obj.FollowedDocumentsUrl);
			Execute("get_FollowedDocumentsUrl");
			return new Uri(FollowedContent.FollowedDocumentsUrl);
		}
	}

	public Uri FollowedSitesUrl
	{
		get
		{
			Load(FollowedContent, (Microsoft.SharePoint.Client.UserProfiles.FollowedContent obj) => obj.FollowedSitesUrl);
			Execute("get_FollowedSitesUrl");
			return new Uri(FollowedContent.FollowedSitesUrl);
		}
	}

	void Microsoft.Office.Server.UserProfiles.IClientAppInterface.SetContext(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase context)
	{
		m_appContext = context;
	}

	private void Load<T>(T clientObject, params Expression<Func<T, object>>[] retrievals) where T : ClientObject
	{
		ClientContext.Load(clientObject, retrievals);
	}

	private void Execute(string methodName)
	{
		try
		{
			using (new SPMonitoredScope("FollowedContentProxy." + methodName))
			{
				ClientContext.ExecuteQuery();
			}
		}
		catch (ServerException ex)
		{
			if (ex.ServerErrorTypeName == typeof(FollowedContentException).FullName)
			{
				ULS.SendTraceTag(8251469u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "FollowContentException with remote CSOM call ollowedContentProxy.Execute, ErrorCode is {0}.", ex.ServerErrorCode);
				throw new FollowedContentException((FollowedContentExceptionCode)ex.ServerErrorCode, ex.Message);
			}
			if (ex.ServerErrorTypeName == typeof(Microsoft.Office.Server.UserProfiles.SocialDataStoreException).FullName)
			{
				ULS.SendTraceTag(8251470u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "SocialDataStoreException with remote CSOM call ollowedContentProxy.Execute, ErrorCode: {0}.", ex.ServerErrorCode);
				throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException((SocialDataStoreExceptionCode)ex.ServerErrorCode, ex.Message);
			}
			ULS.SendExceptionTag(8251471u, ULSCat.msoulscat_SPS_ContentFollowing, ex, "remote CSOM call FollowedContentProxy.Execute()");
			throw;
		}
	}

	private Microsoft.SharePoint.Client.UserProfiles.FollowedItemData FollowedItemDataToClient(FollowedItemData data)
	{
		return FollowedItemData.ToClient(ClientContext, data);
	}

	public FollowResult Follow(Uri url, FollowedItemData data)
	{
		Microsoft.SharePoint.Client.UserProfiles.FollowedItemData data2 = FollowedItemDataToClient(data);
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowResult> clientResult = FollowedContent.Follow(url.ToString(), data2);
		Execute("Follow");
		return FollowResult.ToServer(clientResult.Value);
	}

	public void UpdateFollowedGroupForUser(Uri groupUri, Guid groupId, string loginName)
	{
		FollowedContent.UpdateFollowedGroupForUser(groupUri.ToString(), groupId, loginName);
		Execute("UpdateFollowedGroupsForUser");
	}

	public FollowResult FollowItem(FollowedItem item)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowResult> clientResult = FollowedContent.FollowItem(FollowedItem.ToClient(item));
		Execute("FollowItem");
		return FollowResult.ToServer(clientResult.Value);
	}

	public FollowedItem FindAndUpdateFollowedItem(Uri url)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowedItem> clientResult = FollowedContent.FindAndUpdateFollowedItem(url.ToString());
		Execute("FindAndUpdateFollowedItem");
		return FollowedItem.ToServer(clientResult.Value);
	}

	public void StopFollowing(Uri url)
	{
		FollowedContent.StopFollowing(url.ToString());
		Execute("StopFollowing");
	}

	public bool IsFollowed(Uri url)
	{
		ClientResult<bool> clientResult = FollowedContent.IsFollowed(url.ToString());
		Execute("IsFollowed");
		return clientResult.Value;
	}

	public FollowedStatus GetFollowedStatus(Uri url)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowedStatus> followedStatus = FollowedContent.GetFollowedStatus(url.ToString());
		Execute("GetFollowedStatus");
		return (FollowedStatus)followedStatus.Value;
	}

	public FollowedItem GetItem(Uri url)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowedItem> item = FollowedContent.GetItem(url.ToString());
		Execute("GetItem");
		return FollowedItem.ToServer(item.Value);
	}

	public FollowedItem[] GetItems(FollowedContentQueryOptions options, int subtype)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowedItem[]> items = FollowedContent.GetItems((Microsoft.SharePoint.Client.UserProfiles.FollowedContentQueryOptions)options, subtype);
		Execute("GetItems");
		return Array.ConvertAll(items.Value, (Microsoft.SharePoint.Client.UserProfiles.FollowedItem a) => FollowedItem.ToServer(a));
	}

	public FollowedItem[] GetGroups(int rowLimit)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowedItem[]> groups = FollowedContent.GetGroups(rowLimit);
		Execute("GetGroups");
		return Array.ConvertAll(groups.Value, (Microsoft.SharePoint.Client.UserProfiles.FollowedItem a) => FollowedItem.ToServer(a));
	}

	public void UpdateData(Uri url, FollowedItemData data)
	{
		FollowedContent.UpdateData(url.ToString(), FollowedItemDataToClient(data));
		Execute("UpdateData");
	}

	public FollowedItem RefreshFollowedItem(FollowedItem item)
	{
		ClientResult<Microsoft.SharePoint.Client.UserProfiles.FollowedItem> clientResult = FollowedContent.RefreshFollowedItem(FollowedItem.ToClient(item));
		Execute("RefreshFollowedItem");
		return FollowedItem.ToServer(clientResult.Value);
	}
}
