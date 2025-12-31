using System;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFeedManager", ServerTypeId = "C32F5230-2ED0-48FA-AC80-E2FFA22E3D28")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPSocialFeedManager : Microsoft.Office.Server.Social.ISocialFeedManagerProxy, Microsoft.Office.Server.Social.ISocialOperationManager
{
	private SPMicrofeedManager m_MFManager;

	private SPSocialActor m_Owner;

	private Uri m_PersonalSitePortalUri;

	private SPUserToken m_UserToken;

	private SPSocialFollowingManager m_FollowingManager;

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialActor Owner => m_Owner;

	[ClientCallableProperty(SetProperty = false, ExcludeFromDefaultRetrieve = true)]
	public Uri PersonalSitePortalUri
	{
		get
		{
			if (m_PersonalSitePortalUri == null)
			{
				m_PersonalSitePortalUri = new Uri(new UserProfileManager(m_MFManager.CurrentUser.ServiceContext).MySiteHostUrl);
			}
			return m_PersonalSitePortalUri;
		}
	}

	public SPSocialFollowingManager FollowingManager
	{
		get
		{
			if (m_FollowingManager == null && m_MFManager.CurrentUser.IsUser())
			{
				m_FollowingManager = new SPSocialFollowingManager(m_MFManager);
			}
			return m_FollowingManager;
		}
	}

	internal SPMicrofeedManager MFManager => m_MFManager;

	[ClientCallable]
	public SPSocialFeedManager()
		: this(loadProfile: true)
	{
	}

	internal SPSocialFeedManager(bool loadProfile = true)
	{
		SPSocialFeedManager sPSocialFeedManager = this;
		Action action = delegate
		{
			sPSocialFeedManager.m_MFManager = new SPMicrofeedManager(loadProfile);
			sPSocialFeedManager.m_Owner = new SPSocialActor(sPSocialFeedManager.m_MFManager.CurrentUser);
		};
		this.InvokeWithExceptionTranslation("SPSocialFeedManager", action);
	}

	public SPSocialFeedManager(UserProfile profile)
	{
		SPSocialFeedManager sPSocialFeedManager = this;
		Action action = delegate
		{
			sPSocialFeedManager.m_MFManager = new SPMicrofeedManager(profile);
			sPSocialFeedManager.m_Owner = new SPSocialActor(sPSocialFeedManager.m_MFManager.CurrentUser);
		};
		this.InvokeWithExceptionTranslation("SPSocialFeedManager", action);
	}

	public SPSocialFeedManager(UserProfile profile, SPServiceContext context)
	{
		SPSocialFeedManager sPSocialFeedManager = this;
		Action action = delegate
		{
			sPSocialFeedManager.m_MFManager = new SPMicrofeedManager(profile, context);
			sPSocialFeedManager.m_Owner = new SPSocialActor(sPSocialFeedManager.m_MFManager.CurrentUser);
		};
		this.InvokeWithExceptionTranslation("SPSocialFeedManager", action);
	}

	public SPSocialFeedManager(UserProfile profile, SPServiceContext context, SPUserToken userToken)
	{
		SPSocialFeedManager sPSocialFeedManager = this;
		Action action = delegate
		{
			sPSocialFeedManager.m_MFManager = new SPMicrofeedManager(profile, context);
			sPSocialFeedManager.m_Owner = new SPSocialActor(sPSocialFeedManager.m_MFManager.CurrentUser);
			sPSocialFeedManager.m_UserToken = userToken;
		};
		this.InvokeWithExceptionTranslation("SPSocialFeedManager", action);
	}

	[ClientCallable]
	public SPSocialThread CreatePost(string targetId, SPSocialPostCreationData creationData)
	{
		if (creationData == null)
		{
			throw new ArgumentNullException("creationData");
		}
		return this.InvokeWithExceptionTranslation("CreatePost", delegate
		{
			string postSource = null;
			Uri postSourceUri = null;
			if (creationData.Source != null)
			{
				postSource = creationData.Source.Text;
				postSourceUri = creationData.Source.Uri;
			}
			MBUtilities.UpdateSPAppPostCreationSource(ref postSource, ref postSourceUri);
			creationData.SkipPostSourceUriValidation = true;
			if (!string.IsNullOrEmpty(postSource))
			{
				creationData.Source = new SPSocialLink
				{
					Text = postSource,
					Uri = postSourceUri
				};
			}
			if (string.IsNullOrEmpty(targetId))
			{
				return S2SInvoke("CreatePost", m_MFManager.CurrentUser, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyCreatePost(null, creationData));
			}
			Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(targetId, null, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
			if (sPMicrofeedPostIdentifier != null && sPMicrofeedPostIdentifier.Status == SPMicrofeedStatusCode.Success)
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore sPMicrofeedAttachmentStore = null;
				bool flag = false;
				bool flag2 = false;
				try
				{
					if (sPMicrofeedPostIdentifier.EntityType != Microsoft.Office.Server.Microfeed.MicroBlogEntityType.Site && creationData.Attachment != null && creationData.Attachment.ContentUri == null && creationData.Attachment.Uri != null && Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsAttachmentUri(creationData.Attachment.Uri) && !Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsThumbnailUri(creationData.Attachment.Uri))
					{
						try
						{
							sPMicrofeedAttachmentStore = new Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore(m_MFManager.CurrentUser.Profile, m_MFManager.CurrentUser.ServiceContext);
							creationData.Attachment = new SPSocialAttachment(sPMicrofeedAttachmentStore.PreProcessAttachment(creationData.Attachment.ToMicrofeedLink()));
							flag = true;
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(2884437u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialFeedManager.CreatePost: Exception during attachment preprocessing: {0}", ex.ToString());
							throw new SPSocialException(SPSocialStatusCode.AttachmentError);
						}
					}
					SPSocialThread result = S2SInvoke("CreatePost", targetId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyCreateReply(targetId, creationData));
					flag2 = true;
					return result;
				}
				finally
				{
					if (flag && !flag2)
					{
						sPMicrofeedAttachmentStore.DeletePreProcessedAttachment(creationData.Attachment.ContentUri);
					}
				}
			}
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				m_MFManager.ValidateSocialGraphForTargetSite(targetId);
				Microsoft.Office.Server.Microfeed.MicroBlogEntity microBlogEntity = m_MFManager.CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(targetId, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
				if (microBlogEntity.EntityType != Microsoft.Office.Server.Microfeed.MicroBlogEntityType.Site)
				{
					throw new SPSocialException(SPSocialStatusCode.InvalidOperation);
				}
				return S2SInvoke("CreatePost", microBlogEntity, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyCreatePost(targetId, creationData));
			}
		});
	}

	[ClientCallable]
	public SPSocialAttachment GetPreview(string itemUrl)
	{
		SPSocialAttachment result = null;
		try
		{
			Uri result2 = null;
			if (Uri.TryCreate(itemUrl, UriKind.Absolute, out result2))
			{
				MBUtilities.ValidatePostURI(result2);
				result = Microsoft.Office.Server.Social.SPSocialLinkPreviewManager.GeneratePreview(result2);
			}
			else
			{
				ULS.SendTraceTag(2393627u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetPreview called with non-absolute URL '{0}'", itemUrl);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393628u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetPreview crashed attempting to generate preview for '{1}', Exception: {0}", ex.ToString(), itemUrl);
			throw;
		}
		return result;
	}

	[ClientCallable]
	public SPSocialThread LikePost(string postId)
	{
		if (string.IsNullOrEmpty(postId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "postId");
		}
		return S2SInvoke("LikePost", postId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyLikePost(postId));
	}

	[ClientCallable]
	public SPSocialThread UnlikePost(string postId)
	{
		if (string.IsNullOrEmpty(postId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "postId");
		}
		return S2SInvoke("UnlikePost", postId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyUnlikePost(postId));
	}

	[ClientCallable]
	public SPSocialThread DeletePost(string postId)
	{
		if (string.IsNullOrEmpty(postId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "postId");
		}
		return S2SInvoke("DeletePost", postId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyDeletePost(postId));
	}

	[ClientCallable]
	public SPSocialThread LockThread(string threadId)
	{
		if (string.IsNullOrEmpty(threadId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "threadId");
		}
		return S2SInvoke("LockThread", threadId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyLockThread(threadId));
	}

	[ClientCallable]
	public SPSocialThread UnlockThread(string threadId)
	{
		if (string.IsNullOrEmpty(threadId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "threadId");
		}
		return S2SInvoke("UnlockThread", threadId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyUnlockThread(threadId));
	}

	[ClientCallable]
	public void SuppressThreadNotifications(string threadId)
	{
		if (string.IsNullOrEmpty(threadId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "threadId");
		}
		S2SInvoke("SuppressThreadNotifications", threadId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxySuppressThreadNotifications(threadId));
	}

	[ClientCallable]
	public SPSocialFeed GetFeed(SPSocialFeedType type, SPSocialFeedOptions options)
	{
		return S2SInvoke("GetFeed", m_MFManager.CurrentUser, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyGetFeed(type, options), elevateForIsLocalCheck: false);
	}

	[ClientCallable]
	public SPSocialFeed GetFeedFor(string actorId, SPSocialFeedOptions options)
	{
		if (string.IsNullOrEmpty(actorId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "actorId");
		}
		return this.InvokeWithExceptionTranslation("GetFeedFor", delegate
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				m_MFManager.ValidateSocialGraphForTargetSite(actorId);
				Microsoft.Office.Server.Microfeed.MicroBlogEntity microBlogEntity = m_MFManager.CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(actorId, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
				if (Microsoft.Office.Server.Microfeed.MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
				{
					throw new SPSocialException(SPSocialStatusCode.ItemNotFound);
				}
				return S2SInvoke("GetFeedFor", microBlogEntity, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyGetFeedFor(actorId, options), elevateForIsLocalCheck: false);
			}
		});
	}

	[ClientCallable]
	public SPSocialFeed GetMentions(bool clearUnreadMentions, SPSocialFeedOptions options)
	{
		return this.InvokeWithExceptionTranslation("GetMentions", delegate
		{
			SPSocialFeed result = S2SInvoke("GetMentions", m_MFManager.CurrentUser, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyGetMentions(clearUnreadMentions, options));
			if (clearUnreadMentions)
			{
				m_MFManager.ClearUnreadMentionsCount();
			}
			return result;
		});
	}

	[ClientCallable]
	public int GetUnreadMentionCount()
	{
		return this.InvokeWithExceptionTranslation("GetUnreadMentionCount", () => m_MFManager.GetUnreadMentionsCount());
	}

	[ClientCallable]
	public SPSocialThread GetFullThread(string threadId)
	{
		if (string.IsNullOrEmpty(threadId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "threadId");
		}
		return S2SInvoke("GetFullThread", threadId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyGetFullThread(threadId));
	}

	[ClientCallable]
	public SPSocialActor[] GetAllLikers(string postId)
	{
		if (string.IsNullOrEmpty(postId))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "postId");
		}
		return S2SInvoke("GetAllLikers", postId, (Microsoft.Office.Server.Social.ISocialFeedManagerProxy proxy) => proxy.ProxyGetAllLikers(postId));
	}

	[ClientCallable]
	public SPSocialAttachment CreateImageAttachment(string name, string description, Stream imageData)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "name");
		}
		return this.InvokeWithExceptionTranslation("CreateImageAttachment", delegate
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore sPMicrofeedAttachmentStore = new Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore(m_MFManager.CurrentUser.Profile, m_MFManager.CurrentUser.ServiceContext);
			string[] array = sPMicrofeedAttachmentStore.PutImage(imageData);
			return (array == null || array.Length < 2) ? null : new SPSocialAttachment
			{
				Name = Path.GetFileNameWithoutExtension(name),
				Description = description,
				Uri = new Uri(array[0]),
				PreviewUri = new Uri(array[1])
			};
		});
	}

	[ClientCallable]
	public SPSocialAttachment CreateFileAttachment(string name, string description, Stream fileData)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "name");
		}
		return this.InvokeWithExceptionTranslation("CreateFileAttachment", delegate
		{
			name = Path.GetFileName(name);
			Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore sPMicrofeedAttachmentStore = new Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore(m_MFManager.CurrentUser.Profile, m_MFManager.CurrentUser.ServiceContext);
			string[] array = sPMicrofeedAttachmentStore.PutFile(name, fileData);
			return (array == null || array.Length < 2) ? null : new SPSocialAttachment
			{
				Name = name,
				Description = description,
				Uri = new Uri(array[0]),
				PreviewUri = new Uri(array[1])
			};
		});
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public Stream GetPreviewImage(string url, string key, string iv)
	{
		if (string.IsNullOrEmpty(url))
		{
			throw new ArgumentException("The relative image URL cannot be empty.", "url");
		}
		return this.InvokeWithExceptionTranslation("GetPreviewImage", delegate
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore sPMicrofeedAttachmentStore = new Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore(m_MFManager.CurrentUser.Profile, m_MFManager.CurrentUser.ServiceContext);
			Stream image = sPMicrofeedAttachmentStore.GetImage(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalUrl(m_MFManager.CurrentUser.Profile, url, layouts: false), key, iv);
			RESTfulOperationContext current = RESTfulOperationContext.Current;
			if (current != null)
			{
				current.ResponseStreamContentType = "image/jpeg";
			}
			return image;
		});
	}

	internal SPSocialActor[] GetFollowedSitesWithFeeds()
	{
		return Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(m_MFManager.CurrentUser.GetFollowedSitesWithFeeds(), SPSocialActor.FromEntity);
	}

	internal static void S2SInvokeWithTrustedFeedManager(string name, UserProfile profile, SPServiceContext serviceContext, Action<Microsoft.Office.Server.Social.ISocialFeedManagerProxy> func)
	{
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPSocialFeedManager.S2SInvokeWithImpersonate: " + name))
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				using Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(profile, null, serviceContext, null, appOnly: true);
				try
				{
					Microsoft.Office.Server.Social.ISocialFeedManagerProxy obj;
					if (sPS2SAppExecutionContext.IsLocal)
					{
						obj = new SPSocialFeedManager(profile, serviceContext);
					}
					else
					{
						Microsoft.Office.Server.Social.SPSocialFeedManagerProxy application = sPS2SAppExecutionContext.GetApplication<Microsoft.Office.Server.Social.SPSocialFeedManagerProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block);
						application.ClientFeedManager = MicrofeedStore.GetSocialFeedManagerForUser(sPS2SAppExecutionContext.ClientContext, profile.AccountName);
						obj = application;
					}
					func(obj);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(2169051u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialFeedManager.{0}: Exception: {1}", name, ex.ToString());
					throw;
				}
			}
		}
	}

	private T S2SInvoke<T>(string name, string postId, Func<Microsoft.Office.Server.Social.ISocialFeedManagerProxy, T> func, bool elevateForIsLocalCheck = true)
	{
		return this.InvokeWithExceptionTranslation(name, delegate
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				return S2SInvoke(name, Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(postId, m_MFManager.CurrentUser), func, elevateForIsLocalCheck);
			}
		});
	}

	private T S2SInvoke<T>(string name, Microsoft.Office.Server.Microfeed.MicroBlogEntity mbeTarget, Func<Microsoft.Office.Server.Social.ISocialFeedManagerProxy, T> func, bool elevateForIsLocalCheck = true)
	{
		return this.InvokeWithExceptionTranslation(name, delegate
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				return S2SInvoke(name, Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(mbeTarget), func, elevateForIsLocalCheck);
			}
		});
	}

	private T S2SInvoke<T>(string name, Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase context, Func<Microsoft.Office.Server.Social.ISocialFeedManagerProxy, T> func, bool elevateForIsLocalCheck = true)
	{
		return this.InvokeWithExceptionTranslation(name, delegate
		{
			context.DoNotAutoElevate = !elevateForIsLocalCheck;
			context.Impersonate(m_MFManager.CurrentUser.ServiceContext, m_UserToken);
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPSocialFeedManager." + name))
				{
					try
					{
						using (context)
						{
							T val = ((!context.IsLocal) ? func(context.GetApplication<Microsoft.Office.Server.Social.SPSocialFeedManagerProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block)) : func(this));
							if ((!Microsoft.Office.Server.UserProfiles.SPS2SAppContext.IsOAuthRequest || !Microsoft.Office.Server.UserProfiles.SPS2SAppContext.HasFullControl) && val is Microsoft.Office.Server.Social.ISocialOperationResult socialOperationResult)
							{
								socialOperationResult.PostProcess();
							}
							return val;
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(2495329u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialFeedManager.{0}: Exception: {1}", name, ex.ToString());
						throw;
					}
				}
			}
		});
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyCreatePost(string targetId, SPSocialPostCreationData creationData)
	{
		SPMicrofeedPostOptions sPMicrofeedPostOptions = creationData.ToMicrofeedPostOptions();
		if (!string.IsNullOrEmpty(targetId))
		{
			sPMicrofeedPostOptions.TargetActor = targetId;
		}
		return SPSocialThread.Create(m_MFManager.Post(sPMicrofeedPostOptions), createReferenceTargetDigest: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyCreateReply(string targetId, SPSocialPostCreationData creationData)
	{
		return SPSocialThread.Create(m_MFManager.PostReply(targetId, creationData.ToMicrofeedPostOptions()), createReferenceTargetDigest: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyLikePost(string postId)
	{
		return SPSocialThread.Create(m_MFManager.Like(postId), createReferenceTargetDigest: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyUnlikePost(string postId)
	{
		return SPSocialThread.Create(m_MFManager.UnLike(postId), createReferenceTargetDigest: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyDeletePost(string postId)
	{
		return SPSocialThread.Create(m_MFManager.DeleteById(postId), createReferenceTargetDigest: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyLockThread(string threadId)
	{
		return SPSocialThread.Create(m_MFManager.LockThreadById(threadId), createReferenceTargetDigest: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyUnlockThread(string threadId)
	{
		return SPSocialThread.Create(m_MFManager.UnLockThreadById(threadId), createReferenceTargetDigest: false);
	}

	DBNull Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxySuppressThreadNotifications(string threadId)
	{
		m_MFManager.UnsubscribeFromEMail(threadId);
		return DBNull.Value;
	}

	SPSocialFeed Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetFeed(SPSocialFeedType type, SPSocialFeedOptions options)
	{
		SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = ((options != null) ? options.ToMicrofeedRetrievalOptions() : new SPMicrofeedRetrievalOptions());
		sPMicrofeedRetrievalOptions.GatherUnreadMentionCountForUser = true;
		switch (type)
		{
		case SPSocialFeedType.News:
			sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.TheirAllPosts;
			return new SPSocialFeed(m_MFManager.GetMyConsolidatedFeed(sPMicrofeedRetrievalOptions), createReferenceTargetDigests: true);
		case SPSocialFeedType.Personal:
			sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.TheirAllPosts;
			return new SPSocialFeed(m_MFManager.GetMyPublishedFeed(sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full, ShowPublicView: false), createReferenceTargetDigests: false);
		case SPSocialFeedType.Timeline:
			sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.TheirAllPosts;
			return new SPSocialFeed(m_MFManager.GetMyCategoricalFeed(sPMicrofeedRetrievalOptions), createReferenceTargetDigests: true);
		case SPSocialFeedType.Likes:
			sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.RefLike;
			return new SPSocialFeed(m_MFManager.GetMyPublishedFeed(sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full, ShowPublicView: false), createReferenceTargetDigests: false);
		case SPSocialFeedType.Everyone:
			sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.RootPost | Microsoft.Office.Server.Microfeed.MicroBlogType.ReplyPost | Microsoft.Office.Server.Microfeed.MicroBlogType.Reference;
			return new SPSocialFeed(m_MFManager.GetPublishedFeed("CompanyFeed", sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent), createReferenceTargetDigests: false);
		default:
			throw new ArgumentOutOfRangeException("type");
		}
	}

	SPSocialFeed Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetFeedFor(string actorId, SPSocialFeedOptions options)
	{
		SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = ((options != null) ? options.ToMicrofeedRetrievalOptions() : new SPMicrofeedRetrievalOptions());
		sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.TheirAllPosts;
		return new SPSocialFeed(m_MFManager.GetPublishedFeed(actorId, sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full), createReferenceTargetDigests: false);
	}

	SPSocialFeed Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetMentions(bool clearUnreadMentions, SPSocialFeedOptions options)
	{
		SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = ((options != null) ? options.ToMicrofeedRetrievalOptions() : new SPMicrofeedRetrievalOptions());
		sPMicrofeedRetrievalOptions.IncludedTypes = Microsoft.Office.Server.Microfeed.MicroBlogType.RefMention;
		sPMicrofeedRetrievalOptions.GatherUnreadMentionCountForUser = true;
		return new SPSocialFeed(m_MFManager.GetMyPublishedFeed(sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full, ShowPublicView: false), createReferenceTargetDigests: false);
	}

	SPSocialThread Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetFullThread(string threadId)
	{
		return SPSocialThread.Create(m_MFManager.GetThread(threadId), createReferenceTargetDigest: false);
	}

	SPSocialActor[] Microsoft.Office.Server.Social.ISocialFeedManagerProxy.ProxyGetAllLikers(string postId)
	{
		return Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(m_MFManager.GetLikers(postId), SPSocialActor.FromEntity);
	}
}
