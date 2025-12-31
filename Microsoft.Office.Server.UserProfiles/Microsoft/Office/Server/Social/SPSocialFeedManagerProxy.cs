using System;
using System.IO;
using System.Net;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

internal class SPSocialFeedManagerProxy : Microsoft.Office.Server.UserProfiles.IClientAppInterface, Microsoft.Office.Server.Social.ISocialFeedManagerProxy
{
	private Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase m_AppContext;

	private SocialFeedManager m_ClientFeedManager;

	private ClientContext ClientContext => m_AppContext.ClientContext;

	internal SocialFeedManager ClientFeedManager
	{
		private get
		{
			if (m_ClientFeedManager == null)
			{
				m_ClientFeedManager = new SocialFeedManager(ClientContext);
			}
			return m_ClientFeedManager;
		}
		set
		{
			m_ClientFeedManager = value;
		}
	}

	private T ExecuteQuery<T>(Func<ClientResult<T>> func)
	{
		ClientResult<T> clientResult = func();
		if (ClientContext.HasPendingRequest)
		{
			ClientContext.ExecuteQuery();
		}
		return clientResult.Value;
	}

	private bool BundleAttachmentData(SPSocialPostCreationData creationData, bool useStreamMethod)
	{
		if (creationData.Attachment != null && creationData.Attachment.Uri != null && Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsAttachmentUri(creationData.Attachment.Uri))
		{
			byte[] temporaryAttachmentBytes = SPMicrofeedPost.GetTemporaryAttachmentBytes(creationData.Attachment.Uri);
			MicrofeedStore microfeedStore = new MicrofeedStore(ClientContext);
			if (useStreamMethod)
			{
				microfeedStore.AddDataAsStream(creationData.Attachment.Uri.ToString(), new MemoryStream(temporaryAttachmentBytes));
			}
			else
			{
				microfeedStore.AddData(creationData.Attachment.Uri.ToString(), temporaryAttachmentBytes);
			}
			return true;
		}
		return false;
	}

	void Microsoft.Office.Server.UserProfiles.IClientAppInterface.SetContext(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase appContext)
	{
		m_AppContext = appContext;
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyCreatePost(string targetId, SPSocialPostCreationData creationData)
	{
		bool flag = false;
		SocialThread thread;
		try
		{
			flag = BundleAttachmentData(creationData, useStreamMethod: true);
			thread = ExecuteQuery(() => ClientFeedManager.CreatePost(targetId, SPSocialPostCreationData.ToClient(creationData)));
			return SPSocialThread.FromClient(thread);
		}
		catch (ServerException ex)
		{
			if (!flag || ex.ServerErrorTypeName != "Microsoft.SharePoint.Client.InvalidClientQueryException")
			{
				throw;
			}
		}
		catch (WebException ex2)
		{
			HttpWebResponse httpWebResponse = ex2.Response as HttpWebResponse;
			if (!flag || httpWebResponse == null || httpWebResponse.StatusCode != HttpStatusCode.BadRequest)
			{
				throw;
			}
		}
		BundleAttachmentData(creationData, useStreamMethod: false);
		thread = ExecuteQuery(() => ClientFeedManager.CreatePost(targetId, SPSocialPostCreationData.ToClient(creationData)));
		return SPSocialThread.FromClient(thread);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyCreateReply(string targetId, SPSocialPostCreationData creationData)
	{
		return ((Microsoft.Office.Server.Social.ISocialFeedManagerProxy)this).ProxyCreatePost(targetId, creationData);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyLikePost(string postId)
	{
		SocialThread thread = ExecuteQuery(() => ClientFeedManager.LikePost(postId));
		return SPSocialThread.FromClient(thread);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyUnlikePost(string postId)
	{
		SocialThread thread = ExecuteQuery(() => ClientFeedManager.UnlikePost(postId));
		return SPSocialThread.FromClient(thread);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyDeletePost(string postId)
	{
		SocialThread thread = ExecuteQuery(() => ClientFeedManager.DeletePost(postId));
		return SPSocialThread.FromClient(thread);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyLockThread(string threadId)
	{
		SocialThread thread = ExecuteQuery(() => ClientFeedManager.LockThread(threadId));
		return SPSocialThread.FromClient(thread);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyUnlockThread(string threadId)
	{
		SocialThread thread = ExecuteQuery(() => ClientFeedManager.UnlockThread(threadId));
		return SPSocialThread.FromClient(thread);
	}

	DBNull Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxySuppressThreadNotifications(string threadId)
	{
		return ExecuteQuery(delegate
		{
			ClientFeedManager.SuppressThreadNotifications(threadId);
			return (ClientResult<DBNull>)null;
		});
	}

	SPSocialFeed Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetFeed(SPSocialFeedType type, SPSocialFeedOptions options)
	{
		SocialFeed feed = ExecuteQuery(() => ClientFeedManager.GetFeed((SocialFeedType)type, SPSocialFeedOptions.ToClient(options)));
		return SPSocialFeed.FromClient(feed);
	}

	SPSocialFeed Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetFeedFor(string actorId, SPSocialFeedOptions options)
	{
		SocialFeed feed = ExecuteQuery(() => ClientFeedManager.GetFeedFor(actorId, SPSocialFeedOptions.ToClient(options)));
		return SPSocialFeed.FromClient(feed);
	}

	SPSocialFeed Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetMentions(bool clearUnreadMentions, SPSocialFeedOptions options)
	{
		SocialFeed feed = ExecuteQuery(() => ClientFeedManager.GetMentions(clearUnreadMentions, SPSocialFeedOptions.ToClient(options)));
		return SPSocialFeed.FromClient(feed);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetFullThread(string threadId)
	{
		SocialThread thread = ExecuteQuery(() => ClientFeedManager.GetFullThread(threadId));
		return SPSocialThread.FromClient(thread);
	}

	SPSocialActor[] Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetAllLikers(string postId)
	{
		SocialActor[] input = ExecuteQuery(() => ClientFeedManager.GetAllLikers(postId));
		return Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(input, SPSocialActor.FromClient);
	}
}
