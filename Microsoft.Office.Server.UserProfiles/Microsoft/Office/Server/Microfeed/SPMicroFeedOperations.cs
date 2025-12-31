namespace Microsoft.Office.Server.Microfeed;

internal enum SPMicroFeedOperations
{
	None,
	Post,
	PostReply,
	UpdateDigest,
	DeleteById,
	Like,
	UnLike,
	Lock,
	UnLock,
	GetThread,
	UnsubscribeFromEmail,
	ReferencePosts,
	ServerToServerPosts,
	GetMyPublishedFeed,
	GetPublishedFeed,
	GetMyConsolidatedFeed,
	GetMyCategoricalFeed
}
