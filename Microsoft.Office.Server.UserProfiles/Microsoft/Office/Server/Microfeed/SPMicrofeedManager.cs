using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedManager", ServerTypeId = "C6354BE0-D3CB-41BD-B3B5-A059F6AD6BF3")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMicrofeedManager
{
	private SPMicrofeedThread m_mfThread;

	private SPMicrofeedPost m_mfPost;

	private Microsoft.Office.Server.Microfeed.SocialAdminCapability m_socialAdminCapability;

	[ClientCallableProperty(SetProperty = false)]
	public MicroBlogEntity CurrentUser { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string StaticThreadLink { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsFeedActivityPublic { get; internal set; }

	[ClientCallable]
	public SPMicrofeedManager()
		: this(loadUserProfile: true)
	{
	}

	internal SPMicrofeedManager(bool loadUserProfile = true)
	{
		bool isFullProfile;
		MicroBlogEntity owner;
		if (loadUserProfile)
		{
			UserProfile userProfile = MBUtilities.GetUserProfile(Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.AuthenticatedUserAccountName, Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext, MicrofeedLookupUserProfile.ByAccountName, out isFullProfile);
			owner = new MicroBlogEntity(userProfile);
		}
		else
		{
			owner = new MicroBlogEntity(Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.AuthenticatedUserAccountName, MicroBlogEntity.Placeholder.UserAccount, (Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext.SiteSubscriptionId == Guid.Empty) ? SPServiceApplicationUtilities.DefaultPartitionId : ((Guid)Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext.SiteSubscriptionId));
			isFullProfile = false;
		}
		Initialize(owner, isFullProfile);
	}

	public SPMicrofeedManager(UserProfile userProfile, SPServiceContext context = null)
		: this(userProfile, context, Microsoft.Office.Server.Microfeed.SocialAdminCapability.DoAdminCheck)
	{
	}

	internal SPMicrofeedManager(UserProfile userProfile, SPServiceContext context, Microsoft.Office.Server.Microfeed.SocialAdminCapability socialAdminCapability)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedContext.SetContext(userProfile, context);
		MicroBlogEntity owner = new MicroBlogEntity(userProfile);
		m_socialAdminCapability = socialAdminCapability;
		Initialize(owner, ownerIsFullProfile: true);
	}

	internal SPMicrofeedManager(string userAccountName, Guid partitionId, SPServiceContext context = null, Microsoft.Office.Server.Microfeed.SocialAdminCapability socialAdminCapability = Microsoft.Office.Server.Microfeed.SocialAdminCapability.DoAdminCheck)
	{
		if (string.IsNullOrWhiteSpace(userAccountName))
		{
			throw new ArgumentNullException("userAccountName");
		}
		Microsoft.Office.Server.Microfeed.SPMicrofeedContext.SetContext(context);
		MicroBlogEntity.Placeholder tempEntity = MicroBlogEntity.Placeholder.UserEmail;
		if (!userAccountName.Contains("@"))
		{
			tempEntity = MicroBlogEntity.Placeholder.UserAccount;
		}
		MicroBlogEntity owner = new MicroBlogEntity(userAccountName, tempEntity, partitionId);
		m_socialAdminCapability = socialAdminCapability;
		Initialize(owner);
	}

	public SPMicrofeedManager(string userAccountName, MicrofeedLookupUserProfile lookup, SPServiceContext context = null)
		: this(MBUtilities.GetUserProfile(userAccountName, context, lookup), context)
	{
	}

	internal SPMicrofeedManager(SPServiceContext serviceContext, Guid siteId, Guid webId, Guid uniqueId, Guid partitionId)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedContext.SetContext(serviceContext);
		MicroBlogEntity owner = new MicroBlogEntity(siteId, webId, uniqueId, partitionId);
		StaticThreadLink = string.Empty;
		Initialize(owner);
	}

	private void Initialize(MicroBlogEntity owner, bool ownerIsFullProfile = false)
	{
		if (owner.IsValid())
		{
			SetCurrentUser(owner, ownerIsFullProfile);
		}
	}

	private bool SetCurrentUser(MicroBlogEntity owner, bool ownerIsFullProfile)
	{
		if (owner.ServiceContext == null)
		{
			owner.ServiceContext = Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext;
		}
		CurrentUser = owner;
		if (CurrentUser.SetCurrentUser(this, m_socialAdminCapability, ownerIsFullProfile))
		{
			return ValidateCurrentUser();
		}
		return false;
	}

	private bool ValidateCurrentUser()
	{
		if (!MicroBlogEntity.IsNullOrPlaceholder(CurrentUser))
		{
			if (CurrentUser.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
			{
				if (CurrentUser.IsSelf && !IsFeatureEnabledOnMySiteHost())
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFeatureDisabled);
				}
				StaticThreadLink = CreateStaticThreadLink(CurrentUser.MySiteHostUrl);
				IsFeedActivityPublic = CurrentUser.IsFeedActivityPublic;
			}
			return true;
		}
		return false;
	}

	private bool ResolveCurrentUser()
	{
		if (!MicroBlogEntity.IsNullOrPlaceholder(CurrentUser))
		{
			return true;
		}
		CurrentUser.UserDictionary.LookupUserProfiles(Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext);
		return ValidateCurrentUser();
	}

	internal bool IsPublisher()
	{
		if (CurrentUser.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return CurrentUser.IsPublisher();
		}
		return false;
	}

	internal bool MakePublisher()
	{
		if (CurrentUser.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return CurrentUser.MakePublisher();
		}
		return false;
	}

	internal static bool MakePublisher(Guid PartitionID, FollowedItem followedItem)
	{
		FollowedItem[] followedItems = new FollowedItem[1] { followedItem };
		return MakePublisher(PartitionID, followedItems);
	}

	internal static bool MakePublisher(Guid PartitionID, FollowedItem[] followedItems)
	{
		try
		{
			MicroBlogEntity.MakePublisher(PartitionID, followedItems);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(315422u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.MakePublisher: Failed to publish all followedItems - {0}", ex.ToString());
			return false;
		}
		return true;
	}

	internal static string CreateStaticThreadLink(string mySiteHostUrl)
	{
		if (!string.IsNullOrWhiteSpace(mySiteHostUrl))
		{
			return UrlUtility.EnsureTrailingSlash(mySiteHostUrl) + "ThreadView.aspx";
		}
		return string.Empty;
	}

	public bool IsFeatureEnabledOnPersonalSite(MicroBlogEntity callingUserEntity)
	{
		using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
		{
			if (callingUserEntity == null)
			{
				ULS.SendTraceTag(1426056u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogManager.IsFeatureEnabledOnPersonalSite called with NULL user entity parameter");
				throw new ArgumentNullException("callingUserEntity");
			}
			if (callingUserEntity.EntityType != MicroBlogEntityType.User)
			{
				ULS.SendTraceTag(2142664u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogManager.IsFeatureEnabledOnPersonalSite called with non User entitye type, entity = {0}", callingUserEntity);
				throw new MicrofeedException(SPMicrofeedStatusCode.UnexpectedEntityType);
			}
			bool flag = callingUserEntity.UserCapabilities.HasFlag(PersonalSiteCapabilities.Social);
			ULS.SendTraceTag(381005u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPMicrofeedManager.IsFeatureEnabledOnPersonalSite = [{0}] on PersonalSite [{1}]", flag.ToString(), callingUserEntity.PersonalURI);
			if (flag)
			{
				return true;
			}
			return false;
		}
	}

	public bool IsFeatureEnabledOnMySiteHost()
	{
		using (new SPMonitoredScope("SPMicrofeedManager.IsFeatureEnabledOnMySiteHost"))
		{
			try
			{
				using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
				{
					if (CurrentUser.EntityType != MicroBlogEntityType.User)
					{
						ULS.SendTraceTag(381001u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedManager.IsFeatureEnabledOnMySiteHost = [True] for non-User EntityType [{0}]", CurrentUser.EntityType.ToString());
						return true;
					}
					SPServiceContext serviceContext = Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.ServiceContext;
					UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(serviceContext).GetUserProfileManager();
					if (userProfileManager == null)
					{
						throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
					}
					if (userProfileManager.MySiteHostMicrofeedEnabled)
					{
						return true;
					}
					ULS.SendTraceTag(380999u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedManager.IsFeatureEnabledOnMySiteHost: [False] Feature not activated for {0}.", userProfileManager.MySiteHostUrl);
				}
			}
			catch (Microsoft.Office.Server.UserProfiles.SPS2SAppContextException ex)
			{
				ULS.SendTraceTag(2409815u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPMicrofeedManager.IsFeatureEnabledOnMySiteHost:SPS2SAppContextException:[{0}]", ex.ToString());
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(635267u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.IsFeatureEnabledOnMySiteHost Exception:[{0}]", ex2.ToString());
				throw;
			}
			return false;
		}
	}

	private void ApplyPostDefinition(SPMicrofeedThread mbThread, SPMicrofeedContentFormattingOption formattingOptions = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders)
	{
		mbThread.ResolveUserEntities(CurrentUser.ServiceContext);
		CurrentUser.UserDictionary.LookupUserProfiles(CurrentUser.ServiceContext);
		mbThread.UpdateThreadsForReturnToClient(formattingOptions);
	}

	private static string ExtractTemplatizedPostContent(SPMicrofeedThread mbThread, SPMicrofeedPost mbPost, SPMicrofeedContentFormattingOption mbTemplate)
	{
		string empty = string.Empty;
		string content = mbPost.Content;
		Microsoft.Office.Server.Microfeed.SPMFPDTemplateParser sPMFPDTemplateParser = new Microsoft.Office.Server.Microfeed.SPMFPDTemplateParser(mbThread);
		sPMFPDTemplateParser.TemplatizePost(mbTemplate, mbPost, contentOnly: true);
		empty = mbPost.Content;
		mbPost.Content = content;
		return empty;
	}

	private static Dictionary<string, string> ExtractTemplatizedContentForAllPosts(SPMicrofeedThread mbThread, SPMicrofeedContentFormattingOption mbTemplate)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary[mbThread.RootPost.ID] = ExtractTemplatizedPostContent(mbThread, mbThread.RootPost, mbTemplate);
		foreach (SPMicrofeedPost reply in mbThread.Replies)
		{
			dictionary[reply.ID] = ExtractTemplatizedPostContent(mbThread, reply, mbTemplate);
		}
		return dictionary;
	}

	[ClientCallable]
	public SPMicrofeedThread Post(SPMicrofeedPostOptions postOptions)
	{
		SPMicrofeedThread sPMicrofeedThread = null;
		SPMicrofeedPost post = null;
		string text = string.Empty;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.Post"))
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				try
				{
					ULS.SendTraceTag(6588611u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin SPMicrofeedManager.Post(SPMicrofeedPostOptions postOptions)");
					MicroBlogEntity microBlogEntity = null;
					bool flag = false;
					Uri uri = null;
					Uri uri2 = null;
					if (!string.IsNullOrWhiteSpace(postOptions.TargetActor))
					{
						ValidateSocialGraphForTargetSite(postOptions.TargetActor);
						microBlogEntity = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(postOptions.TargetActor, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
						if (!microBlogEntity.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
						{
							throw new MicrofeedException(SPMicrofeedStatusCode.InvalidPostTarget);
						}
						flag = true;
					}
					if (microBlogEntity == null)
					{
						ULS.SendTraceTag(6588612u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "threadOwnderOverride = CurrentUser");
						microBlogEntity = CurrentUser;
					}
					using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(microBlogEntity);
					using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
					{
						if (!postOptions.SkipPostSourceUriValidation)
						{
							string postSource = postOptions.PostSource;
							Uri postSourceUri = postOptions.PostSourceUri;
							MBUtilities.UpdateSPAppPostCreationSource(ref postSource, ref postSourceUri);
							if (!string.IsNullOrEmpty(postSource))
							{
								postOptions.PostSource = postSource;
								postOptions.PostSourceUri = postSourceUri;
							}
						}
						if (sPS2SSocialAppExecutionContext.IsLocal)
						{
							ULS.SendTraceTag(6588613u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin Post local execution");
							postOptions.CurrentUser = CurrentUser;
							postOptions.ThreadOwner = microBlogEntity;
							if (flag && MicroBlogEntity.HasPersistedPubfeed(microBlogEntity))
							{
								uri = new Uri(microBlogEntity.PersonalURI.AbsoluteUri);
								uri2 = new Uri(microBlogEntity.PersonalURI.AbsoluteUri.TrimEnd('/') + "/Lists/PublishedFeed/FEB96200-6E92-41DB-856B-E8702BCDF33A");
								if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexUserProfileCreateSystemPost))
								{
									int itemId = 0;
									if (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.CreateSystemPostIfItDoesNotExist(microBlogEntity.WebID, microBlogEntity.SiteID, out itemId))
									{
										uri2 = new Uri(microBlogEntity.PersonalURI.AbsoluteUri.TrimEnd('/') + "/Lists/PublishedFeed/DispForm.aspx?ID=" + itemId);
									}
								}
								if (postOptions.ContentUri != null && postOptions.ContentUri != uri2)
								{
									throw new MicrofeedException(SPMicrofeedStatusCode.Only_One_ContentUri_Allowed_Per_Post);
								}
								postOptions.ContentUri = uri2;
								ULS.SendTraceTag(6588614u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Set security trim URI: '{0}'", uri2.OriginalString);
							}
							ValidateNewRootPostOptions(postOptions);
							ULS.SendTraceTag(6588615u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Completed validate new root post options");
							if (flag && (!microBlogEntity.WebTemplateId.HasValue || microBlogEntity.WebTemplateId == 21))
							{
								throw new MicrofeedException(SPMicrofeedStatusCode.InvalidPostTarget);
							}
							ULS.SendTraceTag(6588616u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Create a new micro blog thread");
							sPMicrofeedThread = new SPMicrofeedThread(postOptions.ThreadOwner, CurrentUser);
							Microsoft.Office.Server.Microfeed.MBCProcessor mBCProcessor = new Microsoft.Office.Server.Microfeed.MBCProcessor(postOptions, sPMicrofeedThread);
							postOptions.DataLinks = mBCProcessor.DataLinks;
							postOptions.Content = mBCProcessor.Content;
							sPMicrofeedThread.NewRootPost(postOptions);
							post = sPMicrofeedThread.RootPost;
							if (flag && sPMicrofeedThread.Status == SPMicrofeedStatusCode.Success)
							{
								ULS.SendTraceTag(6588617u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Security Trim URI's");
								if (uri != null)
								{
									CurrentUser.AddUriToSecurityTrimAccessCache(uri);
								}
								if (uri2 != null)
								{
									CurrentUser.AddUriToSecurityTrimAccessCache(uri2);
								}
							}
							if (postOptions.UpdateStatusText && sPMicrofeedThread.RootPost.MediaLink == null && postOptions.ThreadOwner.EntityType == MicroBlogEntityType.User && (postOptions.ContentUri == null || postOptions.ContentUri.AbsoluteUri.Length == 0))
							{
								CurrentUser.SetStatusWithPostContent(ExtractTemplatizedPostContent(sPMicrofeedThread, sPMicrofeedThread.RootPost, SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues_NoHrefs), sPMicrofeedThread.RootPost.ID, isNewStatus: true);
							}
							Dictionary<string, string> templatizedPostContent = ExtractTemplatizedContentForAllPosts(sPMicrofeedThread, SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues);
							HandlePostContentEntities(mBCProcessor, sPMicrofeedThread, postOptions, sPMicrofeedThread.RootPost, null, templatizedPostContent);
							ApplyPostDefinition(sPMicrofeedThread, postOptions.ContentFormattingOption);
							ULS.SendTraceTag(2483358u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "{0} Root Post, {1} Bytes, {2} Mentions, {3} Tags, {4} Links, {5} Attachments [{6}]", postOptions.ThreadOwner.EntityType.ToString(), (!string.IsNullOrEmpty(sPMicrofeedThread.RootPost.Content)) ? sPMicrofeedThread.RootPost.Content.Length : 0, mBCProcessor.MentionMicroBlogEntityCount, mBCProcessor.TagMicroBlogEntityCount, mBCProcessor.UriDataLinkCount, (postOptions.MediaLink != null) ? "1" : "0", sPMicrofeedThread.Identifier);
							SPSocialActionLog sPSocialActionLog = new SPSocialActionLog("NewPost", postOptions.ThreadOwner.EntityType.ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
							sPSocialActionLog.WriteLog();
							text = postOptions.ThreadOwner.EntityType.ToString();
							SPSocialNewPost sPSocialNewPost = new SPSocialNewPost(text, postOptions.ThreadOwner.SiteID.ToString(), postOptions.ThreadOwner.WebID.ToString(), "RootPost", (!string.IsNullOrEmpty(sPMicrofeedThread.RootPost.Content)) ? sPMicrofeedThread.RootPost.Content.Length : 0, mBCProcessor.MentionMicroBlogEntityCount, mBCProcessor.TagMicroBlogEntityCount, mBCProcessor.UriDataLinkCount, (postOptions.MediaLink != null) ? 1 : 0, sPMicrofeedThread.RootPost.ID, YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
							sPSocialNewPost.WriteLog();
							ULS.SendTraceTag(6588618u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End Post local execution");
						}
						else
						{
							ULS.SendTraceTag(6588619u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin Post SPS2App execution");
							sPMicrofeedThread = sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).Post(postOptions);
							ULS.SendTraceTag(6588620u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End Post SPS2App execution");
						}
					}
				}
				catch (MicrofeedException)
				{
					if (ThrowNewPostException(sPMicrofeedThread, post))
					{
						throw;
					}
					sPMicrofeedThread.Status = SPMicrofeedStatusCode.Success;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1578249u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.Post User: [{0}], Exception: [{1}]", CurrentUser.AccountName, ex2.ToString());
					if (ThrowNewPostException(sPMicrofeedThread, post))
					{
						throw;
					}
					ULS.SendTraceTag(6588621u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "New Post success, even though exception was thrown");
					sPMicrofeedThread.Status = SPMicrofeedStatusCode.Success;
				}
			}
		}
		LogSocialActionGenericEngagementData("NewPost", text);
		return sPMicrofeedThread;
	}

	private static void ValidateNewRootPostOptions(SPMicrofeedPostOptions postOptions)
	{
		if (string.IsNullOrWhiteSpace(postOptions.DefinitionName))
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_MicroBlogPost_DefinitionNameIsRequired);
		}
		if (postOptions.DefinitionName == "Microsoft.SharePoint.Microfeed.ReferenceLikePost" || postOptions.DefinitionName == "Microsoft.SharePoint.Microfeed.ReferenceMentionPost" || postOptions.DefinitionName == "Microsoft.SharePoint.Microfeed.ReferenceReplyPost" || postOptions.DefinitionName == "Microsoft.SharePoint.Microfeed.ReferenceTagPost")
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_MicroBlogPost_InvalidDefinitionName);
		}
		postOptions.ValidateURIs();
	}

	[ClientCallable]
	public SPMicrofeedThread PostReply(string postIdentifier, SPMicrofeedPostOptions postReplyOptions)
	{
		SPMicrofeedThread sPMicrofeedThread = null;
		SPMicrofeedPost post = null;
		string text = string.Empty;
		using (Microsoft.Office.Server.UserProfiles.SPS2SMonitor sPS2SMonitor = new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.PostReply"))
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore sPMicrofeedAttachmentStore = null;
			bool flag = false;
			bool flag2 = false;
			try
			{
				postReplyOptions.ValidateURIs();
				Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
				if (sPMicrofeedPostIdentifier != null && sPMicrofeedPostIdentifier.Status == SPMicrofeedStatusCode.Success && sPMicrofeedPostIdentifier.EntityType != MicroBlogEntityType.Site && postReplyOptions.MediaLink != null && postReplyOptions.MediaLink.ContentUri == null && postReplyOptions.MediaLink.Href != null && Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsAttachmentUri(postReplyOptions.MediaLink.Href) && !Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore.IsThumbnailUri(postReplyOptions.MediaLink.Href))
				{
					try
					{
						sPMicrofeedAttachmentStore = new Microsoft.Office.Server.Microfeed.SPMicrofeedAttachmentStore(CurrentUser.Profile, CurrentUser.ServiceContext);
						postReplyOptions.MediaLink = sPMicrofeedAttachmentStore.PreProcessAttachment(postReplyOptions.MediaLink);
						flag = true;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(2884428u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.PostReply: Exception during attachment preprocessing: {0}", ex.ToString());
						throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToAttachPicture);
					}
				}
				ValidateSocialGraphForTargetSite(postIdentifier);
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(sPMicrofeedPostIdentifier);
				using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
				{
					if (!postReplyOptions.SkipPostSourceUriValidation)
					{
						string postSource = postReplyOptions.PostSource;
						Uri postSourceUri = postReplyOptions.PostSourceUri;
						MBUtilities.UpdateSPAppPostCreationSource(ref postSource, ref postSourceUri);
						if (!string.IsNullOrEmpty(postSource))
						{
							postReplyOptions.PostSource = postSource;
							postReplyOptions.PostSourceUri = postSourceUri;
						}
					}
					if (sPS2SSocialAppExecutionContext.IsLocal)
					{
						MicroBlogEntity microBlogEntity = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
						sPMicrofeedThread = new SPMicrofeedThread(microBlogEntity, CurrentUser);
						postReplyOptions.ThreadOwner = microBlogEntity;
						sPMicrofeedThread.FetchRootPost(sPMicrofeedPostIdentifier, forUpdate: true);
						postReplyOptions.DefinitionName = sPMicrofeedThread.RootPost.Definition.DefinitionName;
						postReplyOptions.CurrentUser = CurrentUser;
						Microsoft.Office.Server.Microfeed.MBCProcessor mBCProcessor = new Microsoft.Office.Server.Microfeed.MBCProcessor(postReplyOptions, sPMicrofeedThread);
						postReplyOptions.DataLinks = mBCProcessor.DataLinks;
						postReplyOptions.Content = mBCProcessor.Content;
						sPMicrofeedThread.NewReply(postReplyOptions);
						if (sPMicrofeedThread.Replies != null && sPMicrofeedThread.Replies.Count > 0)
						{
							post = sPMicrofeedThread.Replies[0];
							if (microBlogEntity.EntityType == MicroBlogEntityType.User && MicroBlogEntity.HasPersistedPubfeed(CurrentUser))
							{
								CreateReferencePost(MicroBlogType.RefReply, sPMicrofeedThread.RootPost.Definition.ReferenceReplyPostName, CurrentUser, sPMicrofeedThread.RootPost, sPMicrofeedThread.Replies[0]);
							}
							Dictionary<string, string> templatizedPostContent = ExtractTemplatizedContentForAllPosts(sPMicrofeedThread, SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues);
							HandlePostContentEntities(mBCProcessor, sPMicrofeedThread, postReplyOptions, sPMicrofeedThread.RootPost, sPMicrofeedThread.Replies[0], templatizedPostContent);
							if (CurrentUser.EmailNotificationsEnabled)
							{
								sPMicrofeedThread.ResolveUserEntities(CurrentUser.ServiceContext);
								CurrentUser.UserDictionary.LookupUserProfiles(CurrentUser.ServiceContext);
								MBUtilities.SendReplyNotificationEmails(sPMicrofeedThread.Replies[0], sPMicrofeedThread, templatizedPostContent, mBCProcessor.MicroBlogEntities);
							}
							ULS.SendTraceTag(2483359u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "{0} Reply Post, {1} Bytes, {2} Mentions, {3} Tags, {4} Links, {5} Attachments [{6}]", microBlogEntity.EntityType.ToString(), (!string.IsNullOrEmpty(sPMicrofeedThread.Replies[0].Content)) ? sPMicrofeedThread.Replies[0].Content.Length : 0, mBCProcessor.MentionMicroBlogEntityCount, mBCProcessor.TagMicroBlogEntityCount, mBCProcessor.UriDataLinkCount, (postReplyOptions.MediaLink != null) ? "1" : "0", sPMicrofeedThread.Identifier);
							SPSocialActionLog sPSocialActionLog = new SPSocialActionLog("ReplyPost", microBlogEntity.EntityType.ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
							sPSocialActionLog.WriteLog();
							text = microBlogEntity.EntityType.ToString();
							SPSocialNewPost sPSocialNewPost = new SPSocialNewPost(text, microBlogEntity.SiteID.ToString(), microBlogEntity.WebID.ToString(), "Reply", (!string.IsNullOrEmpty(sPMicrofeedThread.RootPost.Content)) ? sPMicrofeedThread.RootPost.Content.Length : 0, mBCProcessor.MentionMicroBlogEntityCount, mBCProcessor.TagMicroBlogEntityCount, mBCProcessor.UriDataLinkCount, (postReplyOptions.MediaLink != null) ? 1 : 0, sPMicrofeedThread.RootPost.ID, YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
							sPSocialNewPost.WriteLog();
						}
						else
						{
							if (sPMicrofeedThread.Status == SPMicrofeedStatusCode.Success)
							{
								sPMicrofeedThread.Status = SPMicrofeedStatusCode.InvalidReplyRequest;
							}
							ULS.SendTraceTag(2381513u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.PostReply failed to place Reply in thread array, User: [{0}], PostIdentifier: [{1}], Status:[{2}]", CurrentUser.AccountName, postIdentifier, sPMicrofeedThread.Status.ToString());
						}
						ApplyPostDefinition(sPMicrofeedThread, postReplyOptions.ContentFormattingOption);
					}
					else
					{
						sPMicrofeedThread = sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).PostReply(postIdentifier, postReplyOptions);
					}
					sPS2SMonitor.Name += string.Format(CultureInfo.InvariantCulture, " Reply {0}", new object[1] { sPMicrofeedThread.Identifier });
					flag2 = true;
				}
			}
			catch (MicrofeedException)
			{
				if (ThrowNewPostException(sPMicrofeedThread, post))
				{
					throw;
				}
				sPMicrofeedThread.Status = SPMicrofeedStatusCode.Success;
				flag2 = true;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1578250u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.PostReply User: [{0}], PostIdentifier: [{1}], Exception: [{2}]", CurrentUser.AccountName, postIdentifier, ex3.ToString());
				if (ThrowNewPostException(sPMicrofeedThread, post))
				{
					throw;
				}
				sPMicrofeedThread.Status = SPMicrofeedStatusCode.Success;
				flag2 = true;
			}
			finally
			{
				if (flag && !flag2)
				{
					sPMicrofeedAttachmentStore.DeletePreProcessedAttachment(postReplyOptions.MediaLink.ContentUri);
				}
			}
		}
		LogSocialActionGenericEngagementData("ReplyPost", text);
		return sPMicrofeedThread;
	}

	[ClientCallable]
	public SPMicrofeedThread DeleteById(string postIdentifier)
	{
		SPMicrofeedThread sPMicrofeedThread = null;
		string text = string.Empty;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.DeleteById"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
				ValidateSocialGraphForTargetSite(postIdentifier);
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(sPMicrofeedPostIdentifier);
				using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
				{
					if (sPS2SSocialAppExecutionContext.IsLocal)
					{
						MicroBlogEntity microBlogEntity = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
						sPMicrofeedThread = new SPMicrofeedThread(microBlogEntity, CurrentUser);
						sPMicrofeedThread.DeletePost(sPMicrofeedPostIdentifier);
						ULS.SendTraceTag(2483360u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "Delete Post [{0}]", postIdentifier);
						SPSocialActionLog sPSocialActionLog = new SPSocialActionLog("DeletePost", microBlogEntity.EntityType.ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
						sPSocialActionLog.WriteLog();
						text = microBlogEntity.EntityType.ToString();
						SPSocialDeletePost sPSocialDeletePost = new SPSocialDeletePost(text, microBlogEntity.SiteID.ToString(), microBlogEntity.WebID.ToString(), sPMicrofeedPostIdentifier.IsRootPostIdentifier ? "Root" : "Reply", YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
						sPSocialDeletePost.WriteLog();
						if (sPMicrofeedThread.RootPost != null)
						{
							ApplyPostDefinition(sPMicrofeedThread);
						}
						else
						{
							CurrentUser.SetStatusWithPostContent("5E9079CA-7072-4E9D-9846-30FE8743FE6B", postIdentifier, isNewStatus: false);
						}
					}
					else
					{
						ULS.SendTraceTag(2159105u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicroblogManager.DeleteById (not local):[{0}]]", CurrentUser.AccountName);
						sPMicrofeedThread = sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).DeleteById(postIdentifier);
					}
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2762081u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.DeleteById User: [{0}], PostIdentifier: [{1}], Exception: [{2}]", CurrentUser.AccountName, postIdentifier, ex2.ToString());
				throw;
			}
		}
		LogSocialActionGenericEngagementData("DeletePost", text);
		return sPMicrofeedThread;
	}

	[ClientCallable]
	public SPMicrofeedThread LockThreadById(string threadIdentifier)
	{
		SPMicrofeedThread result = null;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.LockThreadByID"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(threadIdentifier, CurrentUser);
				using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
				{
					result = ((!sPS2SSocialAppExecutionContext.IsLocal) ? sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).LockThreadById(threadIdentifier) : LockOrUnlockThreadById(threadIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLockOperation.Lock));
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2762082u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.LockThreadById User: [{0}], ThreadIdentifier: [{1}], Exception: [{2}]", CurrentUser.AccountName, threadIdentifier, ex2.ToString());
				throw;
			}
		}
		return result;
	}

	[ClientCallable]
	public SPMicrofeedThread UnLockThreadById(string threadIdentifier)
	{
		SPMicrofeedThread result = null;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.UnlockThreadByID"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(threadIdentifier, CurrentUser);
				using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
				{
					result = ((!sPS2SSocialAppExecutionContext.IsLocal) ? sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).UnLockThreadById(threadIdentifier) : LockOrUnlockThreadById(threadIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLockOperation.UnLock));
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2762083u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.UnLockThreadById User: [{0}], ThreadIdentifier: [{1}], Exception: [{2}]", CurrentUser.AccountName, threadIdentifier, ex2.ToString());
				throw;
			}
		}
		return result;
	}

	private SPMicrofeedThread LockOrUnlockThreadById(string postIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLockOperation lockOp)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
		ValidateSocialGraphForTargetSite(postIdentifier);
		MicroBlogEntity mbThreadOwner = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
		SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(mbThreadOwner, CurrentUser);
		sPMicrofeedThread.LockThread(sPMicrofeedPostIdentifier, lockOp);
		sPMicrofeedThread.FetchRootPost(sPMicrofeedPostIdentifier, forUpdate: true);
		sPMicrofeedThread.SetAsDigest();
		ApplyPostDefinition(sPMicrofeedThread);
		ULS.SendTraceTag(2483361u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "{0} {1} Post [{2}]", lockOp.ToString(), sPMicrofeedPostIdentifier.EntityType.ToString(), postIdentifier);
		return sPMicrofeedThread;
	}

	internal static bool IsOsc(SPMicrofeedRetrievalOptions feedOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType typeOfPubFeed)
	{
		if (typeOfPubFeed == SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent && feedOptions.IncludedTypes == MicroBlogType.RootPost && feedOptions.ContentOnly && feedOptions.ContentFormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues_NoHrefs && feedOptions.PostDefinitionFilter != null && feedOptions.PostDefinitionFilter.Count == 1)
		{
			return feedOptions.PostDefinitionFilter.Contains("Microsoft.SharePoint.Microfeed.UserPost");
		}
		return false;
	}

	[ClientCallable]
	public SPMicrofeedThreadCollection GetMyPublishedFeed(SPMicrofeedRetrievalOptions feedOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType typeOfPubFeed, bool ShowPublicView = true)
	{
		SPMicrofeedThreadCollection result = null;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.GetMyPublishedFeed"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(CurrentUser);
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					if (IsOsc(feedOptions, typeOfPubFeed))
					{
						CurrentUser.UserDictionary.SocialGraphToLoadFromSocialDataStore(MicroBlogEntityType.None);
					}
					feedOptions.CurrentUser = CurrentUser;
					feedOptions.ThreadOwner = CurrentUser;
					result = CommonPubFeedGetter(feedOptions, typeOfPubFeed, ShowPublicView);
				}
				else
				{
					result = sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetMyPublishedFeed(feedOptions, typeOfPubFeed, ShowPublicView);
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2762112u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetMyPublishedFeed User: [{0}], Exception: [{1}]", CurrentUser.AccountName, ex2.ToString());
				throw;
			}
		}
		return result;
	}

	[ClientCallable]
	public SPMicrofeedThreadCollection GetPublishedFeed(string feedOwner, SPMicrofeedRetrievalOptions feedOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType typeOfPubFeed)
	{
		SPMicrofeedThreadCollection result = null;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.GetPublishedFeed"))
		{
			using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
			{
				ValidateSocialGraphForTargetSite(feedOwner);
				MicroBlogEntity microBlogEntity = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(feedOwner, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
				feedOptions.CurrentUser = CurrentUser;
				feedOptions.ThreadOwner = microBlogEntity;
				if (microBlogEntity.EntityType == MicroBlogEntityType.User && CurrentUser.UserCapabilities.HasFlag(PersonalSiteCapabilities.Guest))
				{
					return new SPMicrofeedThreadCollection();
				}
				if (MicroBlogEntity.IsNullOrPlaceholder(feedOptions.ThreadOwner))
				{
					ULS.SendTraceTag(1091142u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetPublishedFeed: feed owner is null or empty.");
					throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier);
				}
				try
				{
					using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(microBlogEntity);
					result = ((!sPS2SSocialAppExecutionContext.IsLocal) ? sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetPublishedFeed(feedOwner, feedOptions, typeOfPubFeed) : CommonPubFeedGetter(feedOptions, typeOfPubFeed, publicView: true));
				}
				catch (MicrofeedException)
				{
					throw;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(2762113u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetPublishedFeed User: [{0}], feed Owner: [{1}], Exception: [{2}]", CurrentUser.AccountName, (feedOwner == null) ? "" : feedOwner, ex2.ToString());
					throw;
				}
			}
		}
		return result;
	}

	internal SPMicrofeedThreadCollection CommonPubFeedGetter(SPMicrofeedRetrievalOptions feedOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType feedType, bool publicView)
	{
		SPMicrofeedThreadCollection sPMicrofeedThreadCollection = null;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.CommonPubFeedGetter"))
		{
			try
			{
				feedOptions.IsPublicView = publicView;
				if (feedType == SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent)
				{
					feedOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.ConsolidatedFeed;
					feedOptions.PubFeedType = SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent;
				}
				else
				{
					feedOptions.PubFeedType = SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full;
					feedOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed;
					if (!MicroBlogEntity.HasPersistedPubfeed(feedOptions.ThreadOwner))
					{
						ULS.SendTraceTag(1116051u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedManager.CommonPubFeedGetter: pubfeed not found for feed owner {0}.", feedOptions.ThreadOwner.AccountName);
						throw new MicrofeedException(feedOptions.ThreadOwner.PersonalSiteNotFoundCode);
					}
				}
				return CommonGetFeedFor(feedOptions);
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1116052u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.CommonPubFeedGetter: exception retrieving {0} feed.", feedOptions.FeedSource.ToString());
				throw new MicrofeedException(feedOptions.FeedSourceExceptionCode, ex2.Message);
			}
		}
	}

	[ClientCallable]
	public SPMicrofeedThread GetThread(string postIdentifier)
	{
		SPMicrofeedThread sPMicrofeedThread = null;
		string feedType = string.Empty;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.GetThread"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
				ValidateSocialGraphForTargetSite(postIdentifier);
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(sPMicrofeedPostIdentifier);
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					MicroBlogEntity mbThreadOwner = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
					sPMicrofeedThread = new SPMicrofeedThread(mbThreadOwner, CurrentUser);
					sPMicrofeedThread.FetchRootPost(sPMicrofeedPostIdentifier);
					sPMicrofeedThread.FetchReplies(Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxRepliesPerThread);
					ApplyPostDefinition(sPMicrofeedThread);
				}
				else
				{
					sPMicrofeedThread = sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetThread(postIdentifier);
				}
				ULS.SendTraceTag(2483362u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "Get {0} Thread, {1} Replies, [{2}]", sPMicrofeedPostIdentifier.EntityType.ToString(), sPMicrofeedThread.Replies.Count, postIdentifier);
				feedType = sPMicrofeedThread.ThreadOwner.EntityType.ToString();
				SPSocialActionLog sPSocialActionLog = new SPSocialActionLog("GetThread", sPMicrofeedThread.ThreadOwner.EntityType.ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
				sPSocialActionLog.WriteLog();
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2762114u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetThread: exception retrieving {0} feed for feed owner {1}. Exception : {2}", postIdentifier, CurrentUser.AccountName, ex2.ToString());
				throw;
			}
		}
		LogSocialActionGenericEngagementData("GetThread", feedType);
		return sPMicrofeedThread;
	}

	[ClientCallable]
	public SPMicrofeedThreadCollection GetMyConsolidatedFeed(SPMicrofeedRetrievalOptions feedOptions)
	{
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.GetMyConsolidatedFeed"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(CurrentUser);
				sPS2SSocialAppExecutionContext.DoNotAutoElevate = true;
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					ResolveCurrentUser();
					if (!MicroBlogEntity.HasPersistedPubfeed(CurrentUser) && CurrentUser.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
					{
						return new SPMicrofeedThreadCollection();
					}
					CurrentUser.UserDictionary.SocialGraphToLoadFromSocialDataStore(MicroBlogEntityType.Document | MicroBlogEntityType.Site);
					feedOptions.CurrentUser = CurrentUser;
					feedOptions.ThreadOwner = CurrentUser;
					feedOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.ConsolidatedFeed;
					feedOptions.PubFeedType = SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full;
					return CommonGetFeedFor(feedOptions);
				}
				return sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetMyConsolidatedFeed(feedOptions);
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1116053u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetMyConsolidatedFeed: Exception {0}.", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingConsolidatedFeed, ex2.Message);
			}
		}
	}

	[ClientCallable]
	public SPMicrofeedThreadCollection GetMyCategoricalFeed(SPMicrofeedRetrievalOptions feedOptions)
	{
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.GetMyCategoricalFeed"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(CurrentUser);
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					ResolveCurrentUser();
					if (!MicroBlogEntity.HasPersistedPubfeed(CurrentUser) && CurrentUser.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
					{
						return new SPMicrofeedThreadCollection();
					}
					CurrentUser.UserDictionary.SocialGraphToLoadFromSocialDataStore(MicroBlogEntityType.Document | MicroBlogEntityType.Site);
					feedOptions.CurrentUser = CurrentUser;
					feedOptions.ThreadOwner = CurrentUser;
					feedOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.CategoricalFeed;
					feedOptions.PubFeedType = SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Full;
					return CommonGetFeedFor(feedOptions);
				}
				return sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).GetMyCategoricalFeed(feedOptions);
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1116054u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetMyCategoricalFeed: Exception {0}.", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingCategoricalFeed, ex2);
			}
		}
	}

	[ClientCallable]
	public void UnsubscribeFromEMail(string postIdentifier)
	{
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.UnsubscribeFromEMail"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier postIdentifier2 = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(postIdentifier2);
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					FetchMicrofeedPost(postIdentifier);
					if (m_mfPost == null)
					{
						Exception ex = new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_FetchingItem);
						ULS.SendTraceTag(1361569u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.UnsubscribeFromEMail: MicroBlogList_Error_FetchingItem exception for thread ID = [{0}], ex = {1}", postIdentifier, ex.ToString());
						throw ex;
					}
					m_mfPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnsubscribeFromEmail;
					SPMicrofeedStatusCode sPMicrofeedStatusCode = m_mfPost.Commit(bRetainModifiedTime: true);
					switch (sPMicrofeedStatusCode)
					{
					default:
						ULS.SendTraceTag(1361570u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.UnsubscribeFromEMail: failed with status [{0}] for thread ID = [{1}]", sPMicrofeedStatusCode, postIdentifier);
						break;
					case SPMicrofeedStatusCode.InvalidEMailSubscriptionRequest_AlreadyUnsubscribed:
						ULS.SendTraceTag(1361571u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.UnsubscribeFromEMail: InvalidEMailSubscriptionRequest_AlreadyUnsubscribed for thread ID = [{0}]", postIdentifier);
						break;
					case SPMicrofeedStatusCode.Success:
						break;
					}
				}
				else
				{
					sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).UnsubscribeFromEMail(postIdentifier);
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(2762115u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.UnsubscribeFromEMail exception: {0}", ex3.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public SPMicrofeedThread Like(string postIdentifier)
	{
		SPMicrofeedThread result = null;
		string feedType = string.Empty;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.Like"))
		{
			try
			{
				using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
				{
					Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
					ValidateSocialGraphForTargetSite(postIdentifier);
					using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(sPMicrofeedPostIdentifier);
					result = ((!sPS2SSocialAppExecutionContext.IsLocal) ? sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).Like(postIdentifier) : LikeOrUnlikePostById(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like));
					feedType = sPMicrofeedPostIdentifier.EntityType.ToString();
					ULS.SendTraceTag(3548480u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "FeatureUsageEvent: Get {0} Thread, {1} liked for user = [{2}]", sPMicrofeedPostIdentifier.EntityType.ToString(), sPMicrofeedPostIdentifier.Identifier, CurrentUser.DisplayName);
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch
			{
				ULS.SendTraceTag(2762116u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.Like: failed to like [{0}] for user = [{1}]", postIdentifier, CurrentUser.DisplayName);
				throw;
			}
		}
		LogSocialActionGenericEngagementData("LikePost", feedType);
		return result;
	}

	[ClientCallable]
	public SPMicrofeedThread UnLike(string postIdentifier)
	{
		SPMicrofeedThread result = null;
		string feedType = string.Empty;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.UnLike"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
				ValidateSocialGraphForTargetSite(postIdentifier);
				using (Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromPostIdentifier(sPMicrofeedPostIdentifier))
				{
					using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
					{
						result = ((!sPS2SSocialAppExecutionContext.IsLocal) ? sPS2SSocialAppExecutionContext.GetApplication<Microsoft.Office.Server.Microfeed.SPMicrofeedProxy>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block).UnLike(postIdentifier) : LikeOrUnlikePostById(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike));
					}
				}
				feedType = sPMicrofeedPostIdentifier.EntityType.ToString();
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch
			{
				ULS.SendTraceTag(2762117u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.UnLike: failed to like [{0}] for user = [{1}]", postIdentifier, CurrentUser.DisplayName);
				throw;
			}
		}
		LogSocialActionGenericEngagementData("UnlikePost", feedType);
		return result;
	}

	private SPMicrofeedThread LikeOrUnlikePostById(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation likeOp)
	{
		MicroBlogEntity microBlogEntity = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(identifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
		SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(microBlogEntity, CurrentUser);
		SPMicrofeedPost andLikePostByID = sPMicrofeedThread.GetAndLikePostByID(identifier, CurrentUser.AccountName, likeOp);
		if (microBlogEntity.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) && andLikePostByID != null && likeOp == Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like && MicroBlogEntity.HasPersistedPubfeed(CurrentUser))
		{
			CreateReferencePost(MicroBlogType.RefLike, sPMicrofeedThread.RootPost.Definition.ReferenceLikePostName, CurrentUser, sPMicrofeedThread.RootPost, (andLikePostByID == sPMicrofeedThread.RootPost) ? null : andLikePostByID, async: true);
		}
		sPMicrofeedThread.SetAsDigest();
		ApplyPostDefinition(sPMicrofeedThread);
		ULS.SendTraceTag(2483363u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "{0} {1} {2} Post, {3} Likers [{4}]", likeOp.ToString(), identifier.EntityType.ToString(), identifier.IsRootPostIdentifier ? "Root" : "Reply", (andLikePostByID != null) ? andLikePostByID.PeopleCount : 0, identifier.Identifier);
		SPSocialActionLog sPSocialActionLog = new SPSocialActionLog("LikePost", microBlogEntity.EntityType.ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
		sPSocialActionLog.WriteLog();
		SPSocialLikePost sPSocialLikePost = new SPSocialLikePost(identifier.EntityType.ToString(), microBlogEntity.SiteID.ToString(), microBlogEntity.WebID.ToString(), likeOp.ToString(), identifier.IsRootPostIdentifier ? "Root" : "Reply", (andLikePostByID != null) ? andLikePostByID.PeopleCount : 0, YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
		sPSocialLikePost.WriteLog();
		return sPMicrofeedThread;
	}

	internal MicroBlogEntityCollection GetLikers(string postIdentifier)
	{
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.GetLikers"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
				MicroBlogEntity mbThreadOwner = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(sPMicrofeedPostIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
				SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(mbThreadOwner, CurrentUser);
				MicroBlogEntityCollection likers = sPMicrofeedThread.GetLikers(sPMicrofeedPostIdentifier);
				ULS.SendTraceTag(2483392u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "GetLikers {0} {1} Post [{2}]", sPMicrofeedPostIdentifier.EntityType.ToString(), sPMicrofeedPostIdentifier.IsRootPostIdentifier ? "Root" : "Reply", sPMicrofeedPostIdentifier.Identifier);
				return likers;
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch
			{
				ULS.SendTraceTag(2176092u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetLikers: failed to obtain likers of [{0}] for user = [{1}]", postIdentifier, CurrentUser.DisplayName);
				throw;
			}
		}
	}

	[ClientCallable]
	public int GetUnreadMentionsCount()
	{
		int result = 0;
		if (!MicroBlogEntity.HasPersistedPubfeed(CurrentUser))
		{
			return result;
		}
		try
		{
			return CurrentUser.MentionsCount;
		}
		catch
		{
			ULS.SendTraceTag(2762118u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.GetUnreadMentionsCount: failed to get unread mentions count for user = [{0}]", CurrentUser.DisplayName);
			throw;
		}
	}

	[ClientCallable]
	public SPMicrofeedStatusCode ClearUnreadMentionsCount()
	{
		if (MicroBlogEntity.HasPersistedPubfeed(CurrentUser))
		{
			return CurrentUser.ResetUnreadMentionsCount();
		}
		return SPMicrofeedStatusCode.ErrorPersonalSiteNotFound;
	}

	internal static Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationCollection GetLastModifiedTimes(Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus status)
	{
		Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus listBackedLMTRepopulationStatus = status as Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus;
		if (listBackedLMTRepopulationStatus == null)
		{
			listBackedLMTRepopulationStatus = new Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationStatus(status);
		}
		return new Microsoft.Office.Server.Microfeed.ListBackedLMTRepopulationCollection(listBackedLMTRepopulationStatus);
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetRecentEntries(SPServiceContext context, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, TimeSpan feedCacheTTL, out DateTime? lastDeleted)
	{
		lastDeleted = null;
		if (entity.EntityType == Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User || entity.EntityType == Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site)
		{
			ULS.SendTraceTag(2159201u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPMicrofeedManager.GetRecentEntries: Repopulation request for user with URL: {0}, Type: {1}", entity.ParentWebUrl, entity.EntityType.ToString());
			return Microsoft.Office.Server.Microfeed.MicroBlogList.GetMicroBlogPostsForRePopulation(context, entity, feedCacheTTL, out lastDeleted);
		}
		ULS.SendTraceTag(2159202u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedManager.GetRecentEntries: Invalid repopulation request for non-user entity.");
		return null;
	}

	[ClientCallable]
	public SPMicrofeedStatusCode RepopulateLMT(DateTime timeStamp, string secureHash)
	{
		try
		{
			if (!CurrentUser.GetConsolidatedFeed().ValidateSecureHash(timeStamp, secureHash))
			{
				ULS.SendTraceTag(1115808u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedManager.RepopulateLMT: Invalid repopulation request");
				return SPMicrofeedStatusCode.InvalidRequest;
			}
			if (!CurrentUser.GetConsolidatedFeed().RepopulateLMT())
			{
				ULS.SendTraceTag(1115809u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedManager.RepopulateLMT: LMT repopulation request failed");
				return SPMicrofeedStatusCode.ServerError;
			}
			ULS.SendTraceTag(1115810u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedManager.RepopulateLMT: LMT repopulation started");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2762119u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.RepopulateLMT exception: {0}", ex.ToString());
			throw;
		}
		return SPMicrofeedStatusCode.Success;
	}

	[ClientCallable]
	public SPMicrofeedStatusCode AddUserToPostPeopleList(string postIdentifier, string UserLoginName)
	{
		SPMicrofeedStatusCode result = SPMicrofeedStatusCode.Success;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.AddUserToPostPeopleList"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(CurrentUser);
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					FetchMicrofeedPost(postIdentifier);
					AddUserToPostPeopleList(m_mfThread, m_mfPost, UserLoginName);
					return result;
				}
				throw new NotImplementedException();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2762120u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.AddUserToPostPeopleList exception: {0}", ex.ToString());
				throw;
			}
		}
	}

	internal void AddUserToPostPeopleList(SPMicrofeedThread thread, SPMicrofeedPost post, string UserLoginName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicrofeedCacheUpdateAggregator(CurrentUser))
		{
			if (post.Author == CurrentUser && CurrentUser.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
			{
				post.Author = CurrentUser;
				if (CurrentUser.EntityURI != null)
				{
					post.ContentDataCollection.UpdateContentUri(CurrentUser.EntityURI.AbsoluteUri);
				}
			}
			UpdatePeopleList(UserLoginName, bRetainModifiedTime: false, thread, post);
		}
	}

	[ClientCallable]
	public SPMicrofeedStatusCode DeleteUserFromPostPeopleList(string postIdentifier, string UserLoginName)
	{
		SPMicrofeedStatusCode result = SPMicrofeedStatusCode.Success;
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.DeleteUserFromPostPeopleList"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext.FromEntity(CurrentUser);
				if (sPS2SSocialAppExecutionContext.IsLocal)
				{
					FetchMicrofeedPost(postIdentifier);
					DeleteUserFromPeopleList(UserLoginName, bRetainModifiedTime: false);
					return result;
				}
				throw new NotImplementedException();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2762121u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.DeleteUserFromPeopleList exception: {0}", ex.ToString());
				throw;
			}
		}
	}

	private static bool ThrowNewPostException(SPMicrofeedThread thread, SPMicrofeedPost post)
	{
		if (thread == null)
		{
			return true;
		}
		if (post == null)
		{
			return true;
		}
		if (post.NewPost)
		{
			return true;
		}
		return false;
	}

	private static bool TargetIsSiteFeed(string target)
	{
		MicroBlogEntityType EntityType = MicroBlogEntityType.None;
		Guid SiteID = Guid.Empty;
		Guid WebID = Guid.Empty;
		Guid PartitionID = Guid.Empty;
		Guid UniqueID = Guid.Empty;
		Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat microBlogEntityIdentifierFormat = MBUtilities.EntityFormatFromIdentifier(target, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID);
		if (microBlogEntityIdentifierFormat == Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.DottedGuid && EntityType == MicroBlogEntityType.Site)
		{
			return true;
		}
		if (microBlogEntityIdentifierFormat == Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.SiteUrl)
		{
			return true;
		}
		return false;
	}

	internal void ValidateSocialGraphForTargetSite(string target)
	{
		if (TargetIsSiteFeed(target))
		{
			CurrentUser.UserDictionary.SocialGraphToLoadFromSocialDataStore(MicroBlogEntityType.Tag);
		}
	}

	private static void UpdatePeopleList(string UserLoginName, bool bRetainModifiedTime, SPMicrofeedThread mbThread, SPMicrofeedPost mbPost)
	{
		if (mbPost.Author.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			mbPost.UserAddedToPeopleList(UserLoginName);
			mbPost.Commit(bRetainModifiedTime);
			return;
		}
		mbPost.PeopleListUserName = UserLoginName;
		mbPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.Like;
		if (mbPost.Commit(bRetainModifiedTime) == SPMicrofeedStatusCode.Success && (mbPost.MicroBlogType & MicroBlogType.ReplyPost) != MicroBlogType.None)
		{
			mbThread.RootPost.RefPost = mbPost;
			mbThread.RootPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.ReferencePosts;
			mbThread.RootPost.Commit(bRetainModifiedTime);
		}
	}

	private void DeleteUserFromPeopleList(string UserLoginName, bool bRetainModifiedTime)
	{
		DeleteUserFromPeopleList(UserLoginName, bRetainModifiedTime, m_mfThread, m_mfPost);
	}

	private static void DeleteUserFromPeopleList(string UserLoginName, bool bRetainModifiedTime, SPMicrofeedThread mbThread, SPMicrofeedPost mbPost)
	{
		if (mbPost.Author.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			mbPost.UserAddedToPeopleList(UserLoginName);
			mbPost.Commit(bRetainModifiedTime);
			return;
		}
		mbPost.PeopleListUserName = UserLoginName;
		mbPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.UnLike;
		if (mbPost.Commit(bRetainModifiedTime) == SPMicrofeedStatusCode.Success && (mbPost.MicroBlogType & MicroBlogType.ReplyPost) != MicroBlogType.None)
		{
			mbThread.RootPost.RefPost = mbPost;
			mbThread.RootPost.UpdateOperationType = Microsoft.Office.Server.Microfeed.SPMicroFeedOperations.ReferencePosts;
			mbThread.RootPost.Commit(bRetainModifiedTime);
		}
	}

	private void FetchMicrofeedPost(string postIdentifier)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, CurrentUser);
		if (m_mfThread == null)
		{
			FetchMicrofeedThread(identifier);
		}
		if (m_mfPost == null)
		{
			m_mfPost = m_mfThread.GetPostByID(identifier);
		}
	}

	private void FetchMicrofeedThread(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier)
	{
		if (m_mfThread == null)
		{
			MicroBlogEntity mbThreadOwner = CurrentUser.UserDictionary.MBEntityFromPostIdentifier(identifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
			m_mfThread = new SPMicrofeedThread(mbThreadOwner, CurrentUser);
		}
	}

	private void HandlePostAtMention(MicroBlogEntity mbThreadOwner, SPMicrofeedThread mbThread, SPMicrofeedPost refRoot, SPMicrofeedPost refReply, Dictionary<string, string> templatizedPostContent)
	{
		using Microsoft.Office.Server.UserProfiles.SPS2SMonitor sPS2SMonitor = new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.HandlePostAtMention");
		sPS2SMonitor.Name = sPS2SMonitor.Name + " @mention " + mbThreadOwner.AccountName;
		if (CurrentUser.EmailNotificationsEnabled)
		{
			ULS.SendTraceTag(8754067u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Email Notifications enabled for @mention User");
			SPMicrofeedPost post = ((refReply == null) ? refRoot : refReply);
			MBUtilities.SendAtMentionEmail(post, mbThread, templatizedPostContent, mbThreadOwner);
		}
		CreateReferencePost(MicroBlogType.RefMention, refRoot.Definition.ReferenceMentionPostName, mbThreadOwner, refRoot, refReply, async: true);
	}

	private void HandleCompanyFeed(SPMicrofeedPost refRoot, SPMicrofeedPost refReply)
	{
		CreateReferencePost(MicroBlogType.Reference, "Microsoft.SharePoint.Microfeed.InternalReferencePost", CurrentUser.UserDictionary.MBEntityFromEntityIdentifier("CompanyFeed"), refRoot, refReply);
	}

	private void HandlePostTag(MicroBlogEntity mbThreadOwner, SPMicrofeedPost refRoot, SPMicrofeedPost refReply)
	{
		CreateReferencePost(MicroBlogType.RefTag, "Microsoft.SharePoint.Microfeed.ReferenceTagPost", mbThreadOwner, refRoot, refReply);
	}

	private void HandlePostContentEntities(Microsoft.Office.Server.Microfeed.MBCProcessor mbcProcessor, SPMicrofeedThread mbThread, SPMicrofeedPostOptions postOptions, SPMicrofeedPost refRoot, SPMicrofeedPost refReply, Dictionary<string, string> templatizedPostContent)
	{
		ULS.SendTraceTag(6588622u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin HandlePostContentEntities()");
		if (refRoot.Definition.IsNotification)
		{
			CurrentUser.IncrementUnreadMentionsCount();
		}
		else
		{
			int mentionMicroBlogEntityCount = mbcProcessor.MentionMicroBlogEntityCount;
			SPMaxSPRequestResourcesScope sPMaxSPRequestResourcesScope = null;
			if (!Microsoft.Office.Server.Microfeed.MicroBlogLimits.AsyncRefsSupported && mentionMicroBlogEntityCount > 3)
			{
				sPMaxSPRequestResourcesScope = new SPMaxSPRequestResourcesScope(checked(16 + mentionMicroBlogEntityCount * Microsoft.Office.Server.Microfeed.MicroBlogLimits.IncrementalSPReqsPerMentions));
			}
			try
			{
				foreach (MicroBlogEntity microBlogEntity in mbcProcessor.MicroBlogEntities)
				{
					try
					{
						switch (microBlogEntity.EntityType)
						{
						case MicroBlogEntityType.User:
							HandlePostAtMention(microBlogEntity, mbThread, refRoot, refReply, templatizedPostContent);
							break;
						case MicroBlogEntityType.Tag:
							HandlePostTag(microBlogEntity, refRoot, refReply);
							break;
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1869578u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.HandlePostContentEntitiesException: EntityType: [{0}], Exception: [{1}], ", microBlogEntity.EntityType, ex.ToString());
					}
				}
				if (refRoot.Definition.DefinitionName == "Microsoft.SharePoint.Microfeed.UserPost" && postOptions.ThreadOwner.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
				{
					HandleCompanyFeed(refRoot, refReply);
				}
			}
			finally
			{
				if (sPMaxSPRequestResourcesScope != null)
				{
					sPMaxSPRequestResourcesScope.Dispose();
					sPMaxSPRequestResourcesScope = null;
				}
			}
		}
		ULS.SendTraceTag(6588623u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End HandlePostContentEntities()");
	}

	private SPMicrofeedStatusCode CreateReferencePost(MicroBlogType postType, string definitionName, MicroBlogEntity mbThreadOwner, SPMicrofeedPost refRoot, SPMicrofeedPost refReply, bool async = false)
	{
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor("SPMicrofeedManager.CreateReferencePost"))
		{
			try
			{
				if (OkayToCreateReferencePost(refRoot.Author, mbThreadOwner, postType, definitionName, refRoot))
				{
					SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
					sPMicrofeedPostOptions.DefinitionName = definitionName;
					sPMicrofeedPostOptions.PostType = postType;
					sPMicrofeedPostOptions.ThreadOwner = mbThreadOwner;
					sPMicrofeedPostOptions.CurrentUser = CurrentUser;
					sPMicrofeedPostOptions.RefRoot = refRoot;
					sPMicrofeedPostOptions.RefReply = refReply;
					SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(sPMicrofeedPostOptions.ThreadOwner, sPMicrofeedPostOptions.CurrentUser);
					if (async && Microsoft.Office.Server.Microfeed.MicroBlogLimits.AsyncRefsSupported)
					{
						if (refRoot != null)
						{
							sPMicrofeedPostOptions.RefRoot = refRoot.Copy();
						}
						if (refReply != null)
						{
							sPMicrofeedPostOptions.RefReply = refReply.Copy();
						}
						if (MBUtilities.PostAsyncReferencePost(sPMicrofeedThread, sPMicrofeedPostOptions))
						{
							return SPMicrofeedStatusCode.Success;
						}
						ULS.SendTraceTag(2961745u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.CreateReferencePost: Failed to queue async mention handling.");
						return SPMicrofeedStatusCode.ServerError;
					}
					sPMicrofeedThread.NewReferenceRootPost(sPMicrofeedPostOptions);
				}
				else
				{
					ULS.SendTraceTag(2409818u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedManager.CreateReferencePost: it is not ok to create a reference post in this case, type:{0}", postType.ToString());
				}
				return SPMicrofeedStatusCode.Success;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1434334u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.CreateReferencePost: Exception {0}.", ex.ToString());
				return SPMicrofeedStatusCode.ServerError;
			}
		}
	}

	private SPMicrofeedThreadCollection CommonGetFeedFor(SPMicrofeedRetrievalOptions retrievalOptions)
	{
		if (!MicroBlogEntity.IsNullOrPlaceholder(CurrentUser) && CurrentUser.EntityType == MicroBlogEntityType.User && (retrievalOptions.FeedSource != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed || !(retrievalOptions.ThreadOwner != CurrentUser)) && !IsFeatureEnabledOnPersonalSite(CurrentUser))
		{
			ULS.SendTraceTag(1426057u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.CommonGetFeedFor throwing ServerErrorFeatureDisabled, CurrentUser = {0}, FeedSource = {1}, ThreadOwner = {2}", CurrentUser, retrievalOptions.FeedSource, retrievalOptions.ThreadOwner);
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFeatureDisabled);
		}
		using (new Microsoft.Office.Server.UserProfiles.SPS2SMonitor(string.Format(CultureInfo.InvariantCulture, "SPMicrofeedManager.CommonGetFeedFor  {2} {0} Feed {1}", new object[3]
		{
			Enum.GetName(typeof(Microsoft.Office.Server.Microfeed.MicroBlogItemRepository), retrievalOptions.FeedSource),
			Enum.GetName(typeof(MicroBlogType), retrievalOptions.IncludedTypes),
			(retrievalOptions.CurrentUser == retrievalOptions.ThreadOwner) ? "my" : "their"
		})))
		{
			try
			{
				if (retrievalOptions.OlderThan == DateTime.MinValue)
				{
					retrievalOptions.olderThanNullable = null;
				}
				else
				{
					retrievalOptions.olderThanNullable = retrievalOptions.OlderThan;
				}
				if (retrievalOptions.NewerThan == DateTime.MinValue)
				{
					retrievalOptions.newerThanNullable = null;
				}
				else
				{
					retrievalOptions.newerThanNullable = retrievalOptions.NewerThan;
				}
				if (retrievalOptions.newerThanNullable.HasValue && retrievalOptions.olderThanNullable.HasValue && retrievalOptions.newerThanNullable > retrievalOptions.olderThanNullable)
				{
					throw new ArgumentOutOfRangeException("retrievalOptions.newerThanNullable");
				}
				if (retrievalOptions.ThreadCount == 0)
				{
					retrievalOptions.ThreadCount = 20;
				}
				else if (retrievalOptions.ThreadCount > 100)
				{
					retrievalOptions.ThreadCount = 100;
				}
				SPMicrofeedThreadCollection sPMicrofeedThreadCollection = new SPMicrofeedThreadCollection(retrievalOptions.ThreadOwner, retrievalOptions.CurrentUser);
				sPMicrofeedThreadCollection.Populate(retrievalOptions, Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow);
				if (retrievalOptions.GatherUnreadMentionCountForUser)
				{
					sPMicrofeedThreadCollection.CurrentUserUnreadMentionCount = GetUnreadMentionsCount();
				}
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair followedCount in sPMicrofeedThreadCollection.FollowedCounts)
				{
					Microsoft.Office.Server.UserProfiles.UserProfileGlobal.AddFollowedCountToThreadContext(followedCount.EntityType, followedCount.Count);
				}
				ULS.SendTraceTag(2483393u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "Get {0} {1} {2}, {3} threads", (retrievalOptions.CurrentUser == retrievalOptions.ThreadOwner) ? "my" : "their", retrievalOptions.ThreadOwner.EntityType, retrievalOptions.FeedSource, sPMicrofeedThreadCollection.Count);
				SPSocialActionLog sPSocialActionLog = new SPSocialActionLog("GetFeed", retrievalOptions.ThreadOwner.EntityType.ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
				sPSocialActionLog.WriteLog();
				string text = retrievalOptions.ThreadOwner.EntityType.ToString();
				LogSocialActionGenericEngagementData("GetFeed", text);
				if (SPContext.Current != null)
				{
					if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GetFeedAAOMTest1))
					{
						SPUserEngagement.WriteLog("GetFeed_AAOMTest1_UserInTreatment");
					}
					else
					{
						SPUserEngagement.WriteLog("GetFeed_AAOMTest1_UserInControl");
					}
					if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GetFeedAAOMTest2))
					{
						SPUserEngagement.WriteLog("GetFeed_AAOMTest2_UserInTreatment");
					}
					else
					{
						SPUserEngagement.WriteLog("GetFeed_AAOMTest2_UserInControl");
					}
				}
				SPSocialGetFeed sPSocialGetFeed = new SPSocialGetFeed(text, retrievalOptions.ThreadOwner.SiteID.ToString(), retrievalOptions.ThreadOwner.WebID.ToString(), retrievalOptions.FeedSource.ToString(), ((sPMicrofeedThreadCollection.NewestProcessed > retrievalOptions.NewerThan) ? sPMicrofeedThreadCollection.NewestProcessed : retrievalOptions.NewerThan).ToString(), YammerSwitch.IsEnabledNullable.HasValue ? YammerSwitch.IsEnabled.ToString() : "null");
				sPSocialGetFeed.WriteLog();
				return sPMicrofeedThreadCollection;
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(6149018u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.CommonGetFeedFor: SqlException {0}.", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorCannotAccessDatabase, ex2.Message);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1116057u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedManager.CommonGetFeedFor: Exception {0}.", ex3.ToString());
				throw new MicrofeedException(retrievalOptions.FeedSourceExceptionCode, ex3.Message);
			}
		}
	}

	private bool OkayToCreateReferencePost(MicroBlogEntity postAuthor, MicroBlogEntity threadOwner, MicroBlogType postType, string definitionName, SPMicrofeedPost rootPost)
	{
		if (postType == MicroBlogType.RefMention && !MicroBlogEntity.HasPersistedPubfeed(threadOwner))
		{
			return false;
		}
		if (string.IsNullOrWhiteSpace(definitionName))
		{
			return false;
		}
		if (CurrentUser.EntityType != MicroBlogEntityType.User)
		{
			return false;
		}
		if (postType == MicroBlogType.RefReply && postAuthor == CurrentUser)
		{
			return false;
		}
		if (postType == MicroBlogType.RefLike && postAuthor == CurrentUser)
		{
			return false;
		}
		if (postType != MicroBlogType.RefTag && postType != MicroBlogType.RefMention && rootPost != null && rootPost.ContentDataCollection != null && rootPost.ContentDataCollection.TrimmableContentData() != null && rootPost.ContentDataCollection.TrimmableContentData().Count > 0)
		{
			ULS.SendTraceTag(2409819u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedManager.OkayToCreateReferencePost: Error Unsupported: Attempt to create RefPost with a RootPost SecTrim ContentUri. RefType: {0} ", definitionName);
			return false;
		}
		return true;
	}

	private void LogSocialActionGenericEngagementData(string actionName, string feedType)
	{
		try
		{
			SPUserEngagement.WriteLog($"{actionName}_{feedType}Feed");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4064025u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Engagement logging failure: {0}", ex.ToString());
		}
	}
}
