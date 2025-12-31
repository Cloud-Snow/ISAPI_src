using System;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Web.Http;
using System.Web.Http.Controllers;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Follow;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

[RoutePrefix("_vti_bin/DelveApi.ashx")]
public class DelveApiController : ApiController
{
	private Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExecutor executor;

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory DataAccessFactory { private get; set; }

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext ApiContext { get; private set; }

	public DelveApiController()
	{
		DataAccessFactory = new Microsoft.Office.Server.Search.DelveApi.DataAccess.DataAccessFactory(HttpContext.Current);
		ApiContext = DataAccessFactory.CreateDelveApiContext();
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("attachments")]
	[VersionedRoute("{version}/attachments")]
	public virtual object GetExchangeAttachmentById([FromUri] int version, [FromUri] string messageId = null, [FromUri] string attachmentId = null)
	{
		return executor.GetExchangeAttachmentById(version, attachmentId);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{userId}")]
	[VersionedRoute("{version}/people/{userId}")]
	public virtual Task<object> GetUserById([FromUri] int version, [FromUri] string userId, [FromUri] string expand = null)
	{
		return executor.GetUserById(version, userId, expand);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("people/me/settings/delveflags")]
	[VersionedRoute("{version}/people/me/settings/delveflags")]
	public Task<bool> SetUserProfileSettings([FromUri] int version, [FromBody] int flags)
	{
		return executor.SetDelveSettingsFlags(version, flags);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/me/settings/isgraphenabled")]
	[VersionedRoute("{version}/people/me/settings/isgraphenabled")]
	public Task<bool> GetOfficeGraphEnabled([FromUri] int version)
	{
		return executor.GetOfficeGraphEnabled(version);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("people/me/settings/isgraphenabled")]
	[VersionedRoute("{version}/people/me/settings/isgraphenabled")]
	public Task<int> SetOfficeGraphEnabled([FromUri] int version, [FromBody] bool enabled)
	{
		return executor.SetOfficeGraphEnabled(version, enabled);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("people/me/mru")]
	[VersionedRoute("{version}/people/me/mru")]
	public Task<bool> AddToPersonMru([FromUri] int version, [FromBody] PersonMru personMru)
	{
		return executor.AddToPersonMru(version, personMru);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{actorId}/peers")]
	[VersionedRoute("{version}/people/{actorId}/peers")]
	public Task<object> GetPeers([FromUri] int version, [FromUri] string actorId, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string expand = null)
	{
		return executor.GetPeers(version, actorId, top, skip, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{actorId}/directs")]
	[VersionedRoute("{version}/people/{actorId}/directs")]
	public Task<object> GetDirects([FromUri] int version, [FromUri] string actorId, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string expand = null)
	{
		return executor.GetDirects(version, actorId, top, skip, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{actorId}/managers")]
	[VersionedRoute("{version}/people/{actorId}/managers")]
	public Task<object> GetManagers([FromUri] int version, [FromUri] string actorId, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string expand = null)
	{
		return executor.GetManagers(version, actorId, top, skip, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{actorId}/workingwith")]
	[VersionedRoute("{version}/people/{actorId}/workingwith")]
	public Task<object> GetWorkingWith([FromUri] int version, [FromUri] string actorId, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string expand = null)
	{
		return executor.GetWorkingWith(version, actorId, top, skip, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{actorId}/commoncolleagues")]
	[VersionedRoute("{version}/people/{actorId}/commoncolleagues")]
	public Task<object> GetCommonColleagues([FromUri] int version, [FromUri] string actorId, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string expand = null)
	{
		return executor.GetCommonColleagues(version, actorId, top, skip, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{actorId}/relatedpeople")]
	[VersionedRoute("{version}/people/{actorId}/relatedpeople")]
	public Task<object> GetRelatedPeople([FromUri] int version, [FromUri] string actorId, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string expand = null, [FromUri] string excludeTypes = null)
	{
		return executor.GetRelatedPeople(version, actorId, top, skip, expand, excludeTypes);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader(RequirePlatformHeader = false)]
	[VersionedRoute("people/profileimage")]
	[VersionedRoute("{version}/people/profileimage")]
	public Task<HttpResponseMessage> GetPersonProfileImage([FromUri] int version, [FromUri] string token)
	{
		return executor.GetPersonProfileImage(version, token);
	}

	[CustomJsonSerializer(SerializeInternalProperties = true, WrapObjectToPreventJsonHijacking = true)]
	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("people/{userId}/profiledata")]
	[VersionedRoute("{version}/people/{userId}/profiledata")]
	public Task<object> GetDelveProfileData([FromUri] int version, [FromUri] string userId, [FromUri] string expand)
	{
		return executor.GetDelveProfileData(version, userId, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("userprofile/delveflags/{flag}")]
	[VersionedRoute("{version}/userprofile/delveflags/{flag}")]
	public Task<bool> GetUserProfileSettings([FromUri] int version, [FromUri] int flag)
	{
		return executor.GetUserProfileSettings(version, flag);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("userprofile/delveflags/{flag}")]
	[VersionedRoute("{version}/userprofile/delveflags/{flag}")]
	public Task<bool> SetUserProfileSettings([FromUri] int version, [FromUri] int flag, [FromBody] bool flagValue)
	{
		return executor.SetUserProfileSettings(version, flag, flagValue);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("userprofile/haslegacyblog")]
	[VersionedRoute("{version}/userprofile/haslegacyblog")]
	public Task<bool> GetHasLegacyBlog([FromUri] int version, [FromUri] string oneDriveUrl)
	{
		return executor.GetHasLegacyBlog(version, oneDriveUrl);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("search/tags")]
	[VersionedRoute("{version}/search/tags")]
	public Task<object> ActivityTagSearch([FromUri] int version, [FromUri] string queryText = null, [FromUri] string top = null)
	{
		return executor.ActivityTagSearchAsync(version, queryText, top);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("boards")]
	[VersionedRoute("boards/{actorId}")]
	[VersionedRoute("boards/{actorId}/{boardName}")]
	[VersionedRoute("{version}/boards")]
	[VersionedRoute("{version}/boards/{actorId}")]
	[VersionedRoute("{version}/boards/{actorId}/{boardName}")]
	public Task<object> GetBoards([FromUri] int version, [FromUri] string actorId = "me", [FromUri] string boardName = null, [FromUri] string expand = null, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string extraProperties = null, [FromUri] string activityTagIds = null, [FromUri] string queryFilter = null, [FromUri] string excludeTypes = null)
	{
		return executor.GetBoardsAsync(version, actorId, boardName, expand, top, skip, extraProperties, activityTagIds, queryFilter, excludeTypes);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("relatedcontent/{docid}")]
	[VersionedRoute("{version}/relatedcontent/{docid}")]
	public Task<object> GetRelatedContent([FromUri] int version, [FromUri] string docid, [FromUri] string excludeTypes = null)
	{
		return executor.GetRelatedContentAsync(version, docid, excludeTypes);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("search/people")]
	[VersionedRoute("{version}/search/people")]
	public Task<object> PeopleSearch([FromUri] int version, [FromUri] string queryText, [FromUri] string excludeIds = null, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string lcid = null)
	{
		return executor.PeopleSearchAsync(version, queryText, excludeIds, top, skip, lcid);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("search/documents")]
	[VersionedRoute("{version}/search/documents")]
	public Task<object> DocumentsSearch([FromUri] int version, [FromUri] string queryText, [FromUri] string top = null, [FromUri] string skip = null, [FromUri] string lcid = null, [FromUri] string extraProperties = null, [FromUri] string excludeTypes = null, [FromUri] string expand = null)
	{
		return executor.DocumentsSearchAsync(version, queryText, top, skip, lcid, extraProperties, excludeTypes, expand);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader(RequirePlatformHeader = false)]
	[VersionedRoute("license/isdelveenabled")]
	[VersionedRoute("{version}/license/isdelveenabled")]
	public Task<object> GetDelveEnabled([FromUri] int version)
	{
		return executor.GetDelveEnabledAsync(version);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("groups")]
	[VersionedRoute("{version}/groups")]
	public Task<object> GetGroupById([FromUri] int version, [FromUri] string groupId)
	{
		return executor.GetGroupById(version, groupId);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("groups/joinedGroups")]
	[VersionedRoute("{version}/groups/joinedGroups")]
	public Task<object> GetAllUserGroups([FromUri] int version, [FromUri] string userId)
	{
		return executor.GetAllUserGroups(version, userId);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("groups/ismember")]
	[VersionedRoute("{version}/groups/ismember")]
	public Task<bool> IsUserGroupMember([FromUri] int version, [FromUri] string groupId, [FromUri] string userId)
	{
		return executor.IsUserGroupMember(version, groupId, userId);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("groups/isowner")]
	[VersionedRoute("{version}/groups/isowner")]
	public Task<bool> IsUserGroupOwner([FromUri] int version, [FromUri] string groupId, [FromUri] string userId)
	{
		return executor.IsUserGroupOwner(version, groupId, userId);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("groups/join")]
	[VersionedRoute("{version}/groups/join")]
	public Task<bool> AddUserToGroup([FromUri] int version, [FromUri] string groupId, [FromBody] string userId)
	{
		return executor.AddUserToGroup(version, groupId, userId);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("groups/leave")]
	[VersionedRoute("{version}/groups/leave")]
	public Task<bool> RemoveUserFromGroup([FromUri] int version, [FromUri] string groupId, [FromBody] string userId)
	{
		return executor.RemoveUserFromGroup(version, groupId, userId);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("tags")]
	[VersionedRoute("{version}/tags")]
	public Task<object> GetActivityTagsForDocuments([FromUri] int version, [FromUri] string documentIds = null)
	{
		return executor.GetActivityTagsForDocuments(version, documentIds);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("tags/lookup")]
	[VersionedRoute("{version}/tags/lookup")]
	public Task<object> GetActivityTagByTitle([FromUri] int version, [FromUri] string title, [FromUri] bool onlyFollowed = false)
	{
		return executor.GetActivityTagByTitle(version, title, onlyFollowed);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("tags/followed")]
	[VersionedRoute("{version}/tags/followed")]
	public Task<object> GetFollowedActivityTags([FromUri] int version, [FromUri] string top)
	{
		return executor.GetFollowedActivityTags(version, top);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("signals/elevated")]
	[VersionedRoute("{version}/signals/elevated")]
	public Task<bool> SendElevatedSignal([FromUri] int version, RequestSignal requestSignal)
	{
		return executor.SendElevatedSignalAsync(version, requestSignal);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("signals/shown")]
	[VersionedRoute("{version}/signals/shown")]
	public Task<bool> SendShownSignal([FromUri] int version, RequestSignal requestSignal)
	{
		return executor.SendShownSignalAsync(version, requestSignal);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("signals/clicked")]
	[VersionedRoute("{version}/signals/clicked")]
	public Task<bool> SendClickedSignal([FromUri] int version, RequestSignal requestSignal)
	{
		return executor.SendClickedSignalAsync(version, requestSignal);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("signals/feedconsumed")]
	[VersionedRoute("{version}/signals/feedconsumed")]
	public Task<bool> SendFeedConsumedSignal([FromUri] int version)
	{
		return executor.SendFeedConsumedSignal(version);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("signals/batch")]
	[VersionedRoute("{version}/signals/batch")]
	public Task<bool> SendSignalBatch([FromUri] int version, RequestSignal[] requestSignals)
	{
		return executor.SendSignalBatchAsync(version, requestSignals);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("yammer/commentcounts")]
	[VersionedRoute("{version}/yammer/commentcounts")]
	public Task<object> GetYammerCommentCounts([FromUri] int version, [FromBody] YammerCommentCountRequest yammerCommentCountRequest)
	{
		return executor.GetYammerCommentCounts(version, yammerCommentCountRequest.Urls);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("praise/{userName}/all")]
	[VersionedRoute("{version}/praise/{userName}/all")]
	public Task<object> GetAllPraise([FromUri] int version, [FromUri] string userName, [FromUri] DateTime? startDate = null, [FromUri] DateTime? endDate = null, [FromUri] bool includePostedBy = false)
	{
		return executor.GetPraiseAsync(version, userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Given | Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Received, startDate, endDate);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("praise/{userName}/given")]
	[VersionedRoute("{version}/praise/{userName}/given")]
	public Task<object> GetGivenPraise([FromUri] int version, [FromUri] string userName, [FromUri] DateTime? startDate = null, [FromUri] DateTime? endDate = null, [FromUri] bool includePostedBy = false)
	{
		return executor.GetPraiseAsync(version, userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Given, startDate, endDate);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("praise/{userName}/received")]
	[VersionedRoute("{version}/praise/{userName}/received")]
	public Task<object> GetReceivedPraise([FromUri] int version, [FromUri] string userName, [FromUri] DateTime? startDate = null, [FromUri] DateTime? endDate = null, [FromUri] bool includePostedBy = false)
	{
		return executor.GetPraiseAsync(version, userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Received, startDate, endDate);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("praise/{userName}")]
	[VersionedRoute("{version}/praise/{userName}")]
	public object PostPraise([FromUri] int version, [FromUri] string userName, [FromBody] PraisePost praise, [FromUri] bool skipEmailNotification = false)
	{
		return executor.PostPraise(version, userName, praise.BadgeId, praise.Message, skipEmailNotification);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("praise/{praiseId}/like")]
	[VersionedRoute("{version}/praise/{praiseId}/like")]
	public object LikePraise([FromUri] int version, [FromUri] Guid praiseId)
	{
		return executor.SetPraiseLikeUnlike(version, praiseId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange.Like);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("praise/{praiseId}/unlike")]
	[VersionedRoute("{version}/praise/{praiseId}/unlike")]
	public object UnlikePraise([FromUri] int version, [FromUri] Guid praiseId)
	{
		return executor.SetPraiseLikeUnlike(version, praiseId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange.Unlike);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("content/oembed")]
	[VersionedRoute("{version}/content/oembed")]
	public Task<object> GetEmbedData([FromUri] int version, [FromUri] Uri url = null)
	{
		return executor.GetEmbedDataAsync(version, url);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("documents")]
	[VersionedRoute("{version}/documents")]
	public Task<object> GetDocuments([FromUri] int version, [FromUri] string documentIds = null, [FromUri] string extraProperties = null)
	{
		return executor.GetDocuments(version, documentIds, extraProperties);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("documents/follow")]
	[VersionedRoute("{version}/documents/follow")]
	public Task<object> SetDocumentFollow([FromUri] int version, [FromBody] FollowRequest followRequest)
	{
		return executor.FollowOrUnfollowDocument(version, followRequest.WebId, followRequest.SiteId, followRequest.DocLibId, followRequest.FileId, isFollow: true);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("documents/unfollow")]
	[VersionedRoute("{version}/documents/unfollow")]
	public Task<object> SetDocumentUnfollow([FromUri] int version, [FromBody] FollowRequest followRequest)
	{
		return executor.FollowOrUnfollowDocument(version, followRequest.WebId, followRequest.SiteId, followRequest.DocLibId, followRequest.FileId, isFollow: false);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader(RequirePlatformHeader = false)]
	[VersionedRoute("documents/preview")]
	[VersionedRoute("{version}/documents/preview")]
	public Task<HttpResponseMessage> GetDocumentPreview([FromUri] int version, [FromUri] string siteId = null, [FromUri] string webId = null, [FromUri] string uniqueId = null, [FromUri] string token = null, [FromUri] string docId = null, [FromUri] string index = null, [FromUri] string resolution = null, [FromUri] string listItemId = null)
	{
		return executor.GetDocumentPreviewAsync(version, siteId, webId, uniqueId, docId, token, listItemId, index, resolution);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("tags/suggestions")]
	[VersionedRoute("{version}/tags/suggestions")]
	public Task<object> GetTagSuggestions([FromUri] int version, [FromUri] string queryText, [FromUri] int limit)
	{
		return executor.GetActivityTagSuggestionsAsync(version, queryText, limit);
	}

	[HttpPost]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateFormDigest]
	[ValidateHeader]
	[VersionedRoute("notifications/register")]
	[VersionedRoute("{version}/notifications/register")]
	public bool RegisterDevice([FromUri] int version, [FromBody] DeviceRegistrationData deviceData)
	{
		return executor.RegisterDevice(version, deviceData);
	}

	[HttpGet]
	[Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilter]
	[ValidateHeader]
	[VersionedRoute("{*input}")]
	public string GetDefaultResponse([FromUri] int version, [FromUri] string input)
	{
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Requested path not found.");
	}

	public override async Task<HttpResponseMessage> ExecuteAsync(HttpControllerContext controllerContext, CancellationToken cancellationToken)
	{
		executor = new Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExecutor(controllerContext, DataAccessFactory, ApiContext);
		executor.PreExecute();
		HttpResponseMessage responseMessage = await base.ExecuteAsync(controllerContext, cancellationToken).ConfigureAwait(continueOnCapturedContext: false);
		return executor.PostExecute(responseMessage);
	}
}
