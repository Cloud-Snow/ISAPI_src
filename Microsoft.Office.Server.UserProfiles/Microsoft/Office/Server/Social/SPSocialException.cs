using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialExceptionDetails", ServerTypeId = "36C795AA-1404-48D0-91E7-DA9DAA513AAF", ValueObject = true)]
[Serializable]
public class SPSocialException : SPException
{
	private static readonly Dictionary<SPMicrofeedStatusCode, SPSocialStatusCode> ms_MFStatusCodeMap = new Dictionary<SPMicrofeedStatusCode, SPSocialStatusCode>
	{
		{
			SPMicrofeedStatusCode.Success,
			SPSocialStatusCode.OK
		},
		{
			SPMicrofeedStatusCode.InvalidUriInPostOptions,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.InvalidMediaLinkName,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.InvalidMediaLinkURI,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.InvalidMediaLinkSnippetURI,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.Invalid_MicroBlogType_Requested,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.Only_One_ContentUri_Allowed_Per_Post,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.Invalid_Content_Null_Or_Empty,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.Invalid_Content_Length_Greater_Than_512_Chars,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.Invalid_KeyWord_Found_In_Content,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.Invalid_MicroBlogPost_InvalidDefinitionName,
			SPSocialStatusCode.InvalidRequest
		},
		{
			SPMicrofeedStatusCode.InsufficientPermissions,
			SPSocialStatusCode.AccessDenied
		},
		{
			SPMicrofeedStatusCode.InvalidRequest,
			SPSocialStatusCode.AccessDenied
		},
		{
			SPMicrofeedStatusCode.MicroBlogDeletionError_NotOwner,
			SPSocialStatusCode.AccessDenied
		},
		{
			SPMicrofeedStatusCode.InvalidPostTarget,
			SPSocialStatusCode.AccessDenied
		},
		{
			SPMicrofeedStatusCode.InvalidItemId,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.InvalidThreadId,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.MicroBlogList_Error_FetchingItem,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.ServerErrorSiteNotFound,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.ServerErrorPublishedFeedListNotFound,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.ServerErrorPublishedFeedListItemNotFound,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.ServerCacheError_ThreadNotFound,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.IncorrectTenantPartition,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.InvalidUserAccount,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.InvalidKeywordTag,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.Taxonomy_TagNotAvailabelForTagging,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.Taxonomy_TermStoreNotFound,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.InvalidEntityIdentifier,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.UnexpectedEntityType,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SPMicrofeedStatusCode.InvalidLikeRequest,
			SPSocialStatusCode.InvalidOperation
		},
		{
			SPMicrofeedStatusCode.InvalidLockRequest,
			SPSocialStatusCode.InvalidOperation
		},
		{
			SPMicrofeedStatusCode.InvalidReplyRequest,
			SPSocialStatusCode.InvalidOperation
		},
		{
			SPMicrofeedStatusCode.InvalidEMailSubscriptionRequest_NotThread,
			SPSocialStatusCode.InvalidOperation
		},
		{
			SPMicrofeedStatusCode.InvalidLockRequest_LockingNonRootPost,
			SPSocialStatusCode.InvalidOperation
		},
		{
			SPMicrofeedStatusCode.InvalidRequest_PostIsLocked,
			SPSocialStatusCode.InvalidOperation
		},
		{
			SPMicrofeedStatusCode.InvalidLikeRequest_AlreadyMarkedAsLiked,
			SPSocialStatusCode.ItemNotModified
		},
		{
			SPMicrofeedStatusCode.InvalidUnLikeRequest_AlreadyMarkedAsUnLike,
			SPSocialStatusCode.ItemNotModified
		},
		{
			SPMicrofeedStatusCode.InvalidEMailSubscriptionRequest_AlreadyUnsubscribed,
			SPSocialStatusCode.ItemNotModified
		},
		{
			SPMicrofeedStatusCode.InvalidEMailSubscriptionRequest_AlreadySubscribed,
			SPSocialStatusCode.ItemNotModified
		},
		{
			SPMicrofeedStatusCode.InvalidLockRequest_AlreadyMarkedAsLocked,
			SPSocialStatusCode.ItemNotModified
		},
		{
			SPMicrofeedStatusCode.InvalidUnLockRequest_AlreadyMarkedAsUnLocked,
			SPSocialStatusCode.ItemNotModified
		},
		{
			SPMicrofeedStatusCode.ServerErrorFetchingConsolidatedFeed,
			SPSocialStatusCode.CacheReadError
		},
		{
			SPMicrofeedStatusCode.ServerErrorFetchingCategoricalFeed,
			SPSocialStatusCode.CacheReadError
		},
		{
			SPMicrofeedStatusCode.ServerCacheError_CacheNotFound,
			SPSocialStatusCode.CacheReadError
		},
		{
			SPMicrofeedStatusCode.MicroBlogPost_Error_PublishingToCache,
			SPSocialStatusCode.CacheUpdateError
		},
		{
			SPMicrofeedStatusCode.MicroBlogPost_Error_DeletingFromCache,
			SPSocialStatusCode.CacheUpdateError
		},
		{
			SPMicrofeedStatusCode.ServerErrorPublishingToCache,
			SPSocialStatusCode.CacheUpdateError
		},
		{
			SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCanCreate,
			SPSocialStatusCode.PersonalSiteNotFound
		},
		{
			SPMicrofeedStatusCode.ErrorPersonalSiteNotFound,
			SPSocialStatusCode.PersonalSiteNotFound
		},
		{
			SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCanCreateError,
			SPSocialStatusCode.FailedToCreatePersonalSite
		},
		{
			SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCanCreateNoPermissions,
			SPSocialStatusCode.NotAuthorizedToCreatePersonalSite
		},
		{
			SPMicrofeedStatusCode.WarningPersonalSiteNotFoundCannotCreate,
			SPSocialStatusCode.CannotCreatePersonalSite
		},
		{
			SPMicrofeedStatusCode.WarningSiteStorageQuotaExceeded,
			SPSocialStatusCode.StorageQuotaExceeded
		},
		{
			SPMicrofeedStatusCode.InvalidReplyRequest_MaxRepliesPerRootPost_LimitReached,
			SPSocialStatusCode.LimitReached
		},
		{
			SPMicrofeedStatusCode.ServerErrorUnableToAttachPicture,
			SPSocialStatusCode.AttachmentError
		},
		{
			SPMicrofeedStatusCode.InterimPlaceholderEntity,
			SPSocialStatusCode.PartialData
		},
		{
			SPMicrofeedStatusCode.ServerErrorFeatureDisabled,
			SPSocialStatusCode.FeatureDisabled
		},
		{
			SPMicrofeedStatusCode.ServerErrorCannotAccessDatabase,
			SPSocialStatusCode.DatabaseError
		}
	};

	private static readonly Dictionary<FollowedContentExceptionCode, SPSocialStatusCode> ms_FCStatusCodeMap = new Dictionary<FollowedContentExceptionCode, SPSocialStatusCode>
	{
		{
			FollowedContentExceptionCode.ItemAlreadyExists,
			SPSocialStatusCode.ItemNotModified
		},
		{
			FollowedContentExceptionCode.ItemDoesNotExist,
			SPSocialStatusCode.ItemNotFound
		},
		{
			FollowedContentExceptionCode.FollowLimitReached,
			SPSocialStatusCode.LimitReached
		},
		{
			FollowedContentExceptionCode.UnsupportedSite,
			SPSocialStatusCode.InvalidOperation
		},
		{
			FollowedContentExceptionCode.ItemNotFound,
			SPSocialStatusCode.ItemNotFound
		}
	};

	private static readonly Dictionary<SocialDataStoreExceptionCode, SPSocialStatusCode> ms_SDSStatusCodeMap = new Dictionary<SocialDataStoreExceptionCode, SPSocialStatusCode>
	{
		{
			SocialDataStoreExceptionCode.SocialListNotFound,
			SPSocialStatusCode.ItemNotFound
		},
		{
			SocialDataStoreExceptionCode.PersonalSiteNotFound,
			SPSocialStatusCode.PersonalSiteNotFound
		},
		{
			SocialDataStoreExceptionCode.CannotCreatePersonalSite,
			SPSocialStatusCode.CannotCreatePersonalSite
		},
		{
			SocialDataStoreExceptionCode.NoSocialFeatures,
			SPSocialStatusCode.FeatureDisabled
		}
	};

	private static readonly Dictionary<SPSocialStatusCode, LocStringId> ms_StringIdMap = new Dictionary<SPSocialStatusCode, LocStringId>
	{
		{
			SPSocialStatusCode.OK,
			LocStringId.Social_Exception_OK
		},
		{
			SPSocialStatusCode.InvalidRequest,
			LocStringId.Social_Exception_InvalidRequest
		},
		{
			SPSocialStatusCode.AccessDenied,
			LocStringId.Social_Exception_AccessDenied
		},
		{
			SPSocialStatusCode.ItemNotFound,
			LocStringId.Social_Exception_ItemNotFound
		},
		{
			SPSocialStatusCode.InvalidOperation,
			LocStringId.Social_Exception_InvalidOperation
		},
		{
			SPSocialStatusCode.ItemNotModified,
			LocStringId.Social_Exception_ItemNotModified
		},
		{
			SPSocialStatusCode.InternalError,
			LocStringId.Social_Exception_InternalError
		},
		{
			SPSocialStatusCode.CacheReadError,
			LocStringId.Social_Exception_CacheReadError
		},
		{
			SPSocialStatusCode.CacheUpdateError,
			LocStringId.Social_Exception_CacheUpdateError
		},
		{
			SPSocialStatusCode.PersonalSiteNotFound,
			LocStringId.Social_Exception_PersonalSiteNotFound
		},
		{
			SPSocialStatusCode.FailedToCreatePersonalSite,
			LocStringId.Social_Exception_FailedToCreatePersonalSite
		},
		{
			SPSocialStatusCode.NotAuthorizedToCreatePersonalSite,
			LocStringId.Social_Exception_NotAuthorizedToCreatePersonalSite
		},
		{
			SPSocialStatusCode.CannotCreatePersonalSite,
			LocStringId.Social_Exception_CannotCreatePersonalSite
		},
		{
			SPSocialStatusCode.LimitReached,
			LocStringId.Social_Exception_LimitReached
		},
		{
			SPSocialStatusCode.AttachmentError,
			LocStringId.Social_Exception_AttachmentError
		},
		{
			SPSocialStatusCode.PartialData,
			LocStringId.Social_Exception_PartialData
		},
		{
			SPSocialStatusCode.FeatureDisabled,
			LocStringId.Social_Exception_FeatureDisabled
		},
		{
			SPSocialStatusCode.DatabaseError,
			LocStringId.Social_Exception_DatabaseError
		}
	};

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialStatusCode Status { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string InternalTypeName { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string InternalMessage { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public int InternalErrorCode { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string InternalStackTrace { get; private set; }

	public SPSocialException()
	{
	}

	public SPSocialException(string message)
		: base(message)
	{
	}

	public SPSocialException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	internal SPSocialException(string message, SPSocialStatusCode status)
		: base(message, (int)status)
	{
		Status = status;
	}

	internal SPSocialException(SPSocialStatusCode status)
		: this(GetMessage(status), status)
	{
	}

	internal SPSocialException(SocialExceptionDetails details)
		: this((SPSocialStatusCode)details.Status, details.InternalMessage, details.InternalTypeName, details.InternalErrorCode, details.InternalStackTrace)
	{
	}

	internal SPSocialException(MicrofeedException mfException)
		: this(mfException.Status, mfException.Message, mfException.StackTrace)
	{
	}

	internal SPSocialException(SPMicrofeedStatusCode mfStatus, string message, string stackTrace)
		: this(TranslateStatusCode(mfStatus), message, typeof(MicrofeedException).FullName, (int)mfStatus, stackTrace)
	{
	}

	internal SPSocialException(FollowedContentException fcException)
		: this((FollowedContentExceptionCode)fcException.ErrorCode, fcException.Message, fcException.StackTrace)
	{
	}

	internal SPSocialException(FollowedContentExceptionCode fcStatus, string message, string stackTrace)
		: this(TranslateStatusCode(fcStatus), message, typeof(FollowedContentException).FullName, (int)fcStatus, stackTrace)
	{
	}

	internal SPSocialException(Microsoft.Office.Server.UserProfiles.SocialDataStoreException sdsException)
		: this((SocialDataStoreExceptionCode)sdsException.ErrorCode, sdsException.Message, sdsException.StackTrace)
	{
	}

	internal SPSocialException(SocialDataStoreExceptionCode fcStatus, string message, string stackTrace)
		: this(TranslateStatusCode(fcStatus), message, typeof(Microsoft.Office.Server.UserProfiles.SocialDataStoreException).FullName, (int)fcStatus, stackTrace)
	{
	}

	protected SPSocialException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}

	private SPSocialException(SPSocialStatusCode status, string internalMessage, string internalTypeName, int internalErrorCode, string internalStackTrace)
		: base(GetMessage(status, internalTypeName, internalErrorCode), (int)status)
	{
		Status = status;
		InternalTypeName = internalTypeName;
		InternalMessage = internalMessage;
		InternalErrorCode = internalErrorCode;
		InternalStackTrace = internalStackTrace;
	}

	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		base.GetObjectData(info, context);
		info.AddValue("Status", Status);
		info.AddValue("InternalTypeName", InternalTypeName);
		info.AddValue("InternalMessage", InternalMessage);
		info.AddValue("InternalErrorCode", InternalErrorCode);
		info.AddValue("InternalStackTrace", InternalStackTrace);
	}

	internal static SPSocialStatusCode TranslateStatusCode(SPMicrofeedStatusCode mfStatus)
	{
		if (ms_MFStatusCodeMap.TryGetValue(mfStatus, out var value))
		{
			return value;
		}
		return SPSocialStatusCode.InternalError;
	}

	internal static SPSocialStatusCode TranslateStatusCode(FollowedContentExceptionCode fcStatus)
	{
		if (ms_FCStatusCodeMap.TryGetValue(fcStatus, out var value))
		{
			return value;
		}
		return SPSocialStatusCode.InternalError;
	}

	internal static SPSocialStatusCode TranslateStatusCode(SocialDataStoreExceptionCode sdsStatus)
	{
		if (ms_SDSStatusCodeMap.TryGetValue(sdsStatus, out var value))
		{
			return value;
		}
		return SPSocialStatusCode.InternalError;
	}

	private static string GetMessage(SPSocialStatusCode status)
	{
		if (ms_StringIdMap.TryGetValue(status, out var value))
		{
			return StringResourceManager.GetString(value);
		}
		return StringResourceManager.GetString(LocStringId.Social_Exception_InternalError);
	}

	private static string GetMessage(SPSocialStatusCode status, string internalTypeName, int internalErrorCode)
	{
		string format = StringResourceManager.GetString(LocStringId.Social_Exception_DetailFormat);
		return string.Format(CultureInfo.InvariantCulture, format, new object[3]
		{
			GetMessage(status),
			internalTypeName,
			internalErrorCode
		});
	}
}
