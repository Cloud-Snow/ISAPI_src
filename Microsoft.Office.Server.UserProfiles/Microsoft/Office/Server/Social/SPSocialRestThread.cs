using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialRestThread", ServerTypeId = "10237333-95CE-447D-80F0-2025548F7DA5", ObjectUrlPathPropertyName = "Microsoft.Office.Server.Social.SocialRestResourceUrlPath.GetUrlPath", EntityKeyPropertyNames = "ID")]
public class SPSocialRestThread
{
	public SPSocialFeedManager SocialFeedManager => SocialRestActor.SocialRestFeedManager.SocialFeedManager;

	public SPSocialRestActor SocialRestActor { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	public string ID
	{
		get
		{
			if (SocialThread == null)
			{
				return null;
			}
			return SocialThread.Id;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialThread SocialThread { get; internal set; }

	[ClientCallable]
	public SPSocialRestThread()
	{
		SocialRestActor = new SPSocialRestActor();
	}

	internal SPSocialRestThread(SPSocialRestActor socialRestActor)
	{
		SocialRestActor = socialRestActor;
	}

	[ClientCallableMethod(Name = "Like", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread LikeResource([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("LikeResource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				SocialThread = SocialFeedManager.LikePost(ID);
				return this;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114953u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.Like get Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "UnLike", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread UnLikeResource([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("UnLikeResource Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				SocialThread = SocialFeedManager.UnlikePost(ID);
				return this;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200338u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.UnLikeResource Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Likers", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialActor[] LikersResource([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("LikersResource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				return SocialFeedManager.GetAllLikers(ID);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114955u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.LikersResource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Lock", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread LockResource([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("LockResource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				SocialThread = SocialFeedManager.LockThread(ID);
				return this;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114956u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.LockResource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "UnLock", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread UnLockResource([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("UnLock Resource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				SocialThread = SocialFeedManager.UnlockThread(ID);
				return this;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200339u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.UnLockResource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Reply", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread ReplyResource([ClientCallableParameter(Name = "restCreationData", RESTfulParameterSource = RESTfulParameterSource.Body)] SPSocialRestPostCreationData restCreationData)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("ReplyResource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				if (restCreationData == null)
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "restCreationData"));
				}
				if (string.IsNullOrEmpty(restCreationData.ID))
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "restCreationData.ID"));
				}
				if (restCreationData.PostCreationData != null && string.IsNullOrEmpty(restCreationData.PostCreationData.ContentText))
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "restCreationData.PostCreationData.ContentText"));
				}
				if (restCreationData.ID.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || restCreationData.ID.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
				{
					throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_InvalidArgument, "restCreationData.ID"));
				}
				SocialThread = SocialFeedManager.CreatePost(restCreationData.ID, restCreationData.PostCreationData);
				return this;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200340u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.ReplyResource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Delete", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public void DeleteResource([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("DeleteResource", Microsoft.Office.Server.Social.RESTMonitorType.ChildResource))
			{
				SocialThread = SocialFeedManager.DeletePost(ID);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200341u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.DeleteResource Exception:[{0}]", ex.ToString());
			throw;
		}
	}
}
