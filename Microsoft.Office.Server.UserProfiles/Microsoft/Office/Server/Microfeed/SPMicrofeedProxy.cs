using System;
using System.IO;
using System.Net;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedProxy : Microsoft.Office.Server.UserProfiles.IClientAppInterface
{
	private Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase m_appContext;

	private MicrofeedManager m_microfeedMgr;

	protected ClientContext ClientContext => m_appContext.ClientContext;

	internal MicrofeedManager ClientMicrofeedManager
	{
		get
		{
			if (m_microfeedMgr == null)
			{
				m_microfeedMgr = new MicrofeedManager(ClientContext);
				ClientContext.Load(m_microfeedMgr);
			}
			return m_microfeedMgr;
		}
	}

	void Microsoft.Office.Server.UserProfiles.IClientAppInterface.SetContext(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase context)
	{
		m_appContext = context;
	}

	internal bool Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations op)
	{
		try
		{
			using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedProxy.{0}.#Execute", op.ToString()))
			{
				if (ClientContext.HasPendingRequest)
				{
					ClientContext.ExecuteQuery();
					return true;
				}
			}
		}
		catch (Exception e)
		{
			ULS.SendTraceTag(1434370u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, m_appContext.GetExceptionLogText(e));
		}
		return false;
	}

	internal SPMicrofeedThreadCollection GetMyPublishedFeed(SPMicrofeedRetrievalOptions feedOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType typeOfPubFeed, bool ShowPublicView)
	{
		ClientResult<MicrofeedThreadCollection> myPublishedFeed = ClientMicrofeedManager.GetMyPublishedFeed(feedOptions.ToClient(), (MicrofeedPublishedFeedType)typeOfPubFeed, ShowPublicView);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.GetMyPublishedFeed);
		return SPMicrofeedThreadCollection.ToServer(myPublishedFeed.Value);
	}

	internal SPMicrofeedThreadCollection GetPublishedFeed(string feedOwner, SPMicrofeedRetrievalOptions feedOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType typeOfPubFeed)
	{
		ClientResult<MicrofeedThreadCollection> publishedFeed = ClientMicrofeedManager.GetPublishedFeed(feedOwner, feedOptions.ToClient(), (MicrofeedPublishedFeedType)typeOfPubFeed);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.GetPublishedFeed);
		return SPMicrofeedThreadCollection.ToServer(publishedFeed.Value);
	}

	internal SPMicrofeedThreadCollection GetMyConsolidatedFeed(SPMicrofeedRetrievalOptions feedOptions)
	{
		ClientResult<MicrofeedThreadCollection> myConsolidatedFeed = ClientMicrofeedManager.GetMyConsolidatedFeed(feedOptions.ToClient());
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.GetMyConsolidatedFeed);
		return SPMicrofeedThreadCollection.ToServer(myConsolidatedFeed.Value);
	}

	public SPMicrofeedThreadCollection GetMyCategoricalFeed(SPMicrofeedRetrievalOptions feedOptions)
	{
		ClientResult<MicrofeedThreadCollection> myCategoricalFeed = ClientMicrofeedManager.GetMyCategoricalFeed(feedOptions.ToClient());
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.GetMyCategoricalFeed);
		return SPMicrofeedThreadCollection.ToServer(myCategoricalFeed.Value);
	}

	internal SPMicrofeedThread Post(SPMicrofeedPostOptions postOptions)
	{
		bool flag = false;
		MicrofeedPostOptions postOptions2 = SPMicrofeedPostOptions.ToClient(postOptions);
		ClientResult<MicrofeedThread> clientResult;
		try
		{
			flag = PrepForAttachmentIfNecessary(postOptions, useStreamMethod: true);
			clientResult = ClientMicrofeedManager.Post(postOptions2);
			Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Post);
			return SPMicrofeedThread.ToServer(clientResult.Value);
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
		PrepForAttachmentIfNecessary(postOptions, useStreamMethod: false);
		clientResult = ClientMicrofeedManager.Post(postOptions2);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Post);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}

	private bool PrepForAttachmentIfNecessary(SPMicrofeedPostOptions postOptions, bool useStreamMethod)
	{
		if (postOptions.MediaLink == null || postOptions.MediaLink.Href == null || !Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsAttachmentUri(postOptions.MediaLink.Href))
		{
			return false;
		}
		byte[] array = null;
		array = SPMicrofeedPost.GetTemporaryAttachmentBytes(postOptions.MediaLink.Href);
		MicrofeedStore microfeedStore = new MicrofeedStore(ClientContext);
		if (useStreamMethod)
		{
			microfeedStore.AddDataAsStream(postOptions.MediaLink.Href.ToString(), new MemoryStream(array));
		}
		else
		{
			microfeedStore.AddData(postOptions.MediaLink.Href.ToString(), array);
		}
		return true;
	}

	internal SPMicrofeedThread PostReply(string threadID, SPMicrofeedPostOptions postReplyOptions)
	{
		bool flag = false;
		MicrofeedPostOptions postReplyOptions2 = SPMicrofeedPostOptions.ToClient(postReplyOptions);
		ClientResult<MicrofeedThread> clientResult;
		try
		{
			flag = PrepForAttachmentIfNecessary(postReplyOptions, useStreamMethod: true);
			clientResult = ClientMicrofeedManager.PostReply(threadID, postReplyOptions2);
			Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.PostReply);
			return SPMicrofeedThread.ToServer(clientResult.Value);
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
		PrepForAttachmentIfNecessary(postReplyOptions, useStreamMethod: false);
		clientResult = ClientMicrofeedManager.PostReply(threadID, postReplyOptions2);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.PostReply);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}

	internal SPMicrofeedThread DeleteById(string postIdentifier)
	{
		ClientResult<MicrofeedThread> clientResult = ClientMicrofeedManager.DeleteById(postIdentifier);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.DeleteById);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}

	internal SPMicrofeedThread LockThreadById(string threadIdentifier)
	{
		ClientResult<MicrofeedThread> clientResult = ClientMicrofeedManager.LockThreadById(threadIdentifier);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Lock);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}

	internal SPMicrofeedThread UnLockThreadById(string threadIdentifier)
	{
		ClientResult<MicrofeedThread> clientResult = ClientMicrofeedManager.UnLockThreadById(threadIdentifier);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLock);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}

	internal SPMicrofeedThread GetThread(string threadID)
	{
		ClientResult<MicrofeedThread> thread = ClientMicrofeedManager.GetThread(threadID);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.GetThread);
		return SPMicrofeedThread.ToServer(thread.Value);
	}

	internal void UnsubscribeFromEMail(string threadIdentifier)
	{
		ClientMicrofeedManager.UnsubscribeFromEMail(threadIdentifier);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnsubscribeFromEmail);
	}

	internal SPMicrofeedThread Like(string postIdentifier)
	{
		ClientResult<MicrofeedThread> clientResult = ClientMicrofeedManager.Like(postIdentifier);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Like);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}

	internal SPMicrofeedThread UnLike(string postIdentifier)
	{
		ClientResult<MicrofeedThread> clientResult = ClientMicrofeedManager.UnLike(postIdentifier);
		Execute(Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLike);
		return SPMicrofeedThread.ToServer(clientResult.Value);
	}
}
