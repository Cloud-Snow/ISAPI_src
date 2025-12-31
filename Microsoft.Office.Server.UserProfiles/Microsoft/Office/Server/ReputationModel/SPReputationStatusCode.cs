namespace Microsoft.Office.Server.ReputationModel;

internal enum SPReputationStatusCode
{
	InvalidItem_NotFound,
	InvalidList_NotFound,
	InvalidListID_NotGuid,
	InvalidLikeRequest_UserAlreadyLiked,
	InvalidLikeRequest_MissingFields,
	InvalidUnLikeRequest_UserNotFound,
	InvalidRateRequest_InvalidRating,
	InvalidRateRequest_MissingFields,
	InvalidRequest_SiteReadOnly
}
