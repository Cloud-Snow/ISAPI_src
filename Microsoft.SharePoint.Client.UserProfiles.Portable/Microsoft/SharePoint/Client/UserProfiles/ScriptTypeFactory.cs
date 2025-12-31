using System;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.SharePoint.Client.UserProfiles;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.UserProfiles.FollowedContent" => new FollowedContent(context, null), 
			"SP.UserProfiles.FollowedItemData" => new FollowedItemData(context, (ObjectPath)null), 
			"SP.UserProfiles.HashTagCollection" => new HashTagCollection(context, null), 
			"SP.UserProfiles.PeopleManager" => new PeopleManager(context, null), 
			"SP.UserProfiles.PersonProperties" => new PersonProperties(context, null), 
			"SP.UserProfiles.ProfileImageStore" => new ProfileImageStore(context, null), 
			"SP.UserProfiles.ProfileLoader" => new ProfileLoader(context, null), 
			"SP.Microfeed.MicrofeedPostDefinitionManager" => new MicrofeedPostDefinitionManager(context, null), 
			"SP.Microfeed.MicrofeedAttachmentStore" => new MicrofeedAttachmentStore(context, null), 
			"SP.Microfeed.MicrofeedData" => new MicrofeedData(context, null), 
			"SP.Microfeed.MicrofeedDataCollection" => new MicrofeedDataCollection(context, null), 
			"SP.Microfeed.MicrofeedManager" => new MicrofeedManager(context, null), 
			"SP.Microfeed.MicrofeedPostOptionCollection" => new MicrofeedPostOptionCollection(context, null), 
			"SP.Microfeed.MicrofeedStore" => new MicrofeedStore(context, null), 
			"SP.Social.SocialFeedManager" => new SocialFeedManager(context, null), 
			"SP.Social.SocialFollowingManager" => new SocialFollowingManager(context, null), 
			"SP.Social.SocialRestActor" => new SocialRestActor(context, null), 
			"SP.Social.SocialRestFeed" => new SocialRestFeed(context, null), 
			"SP.Social.SocialRestFeedManager" => new SocialRestFeedManager(context, null), 
			"SP.Social.SocialRestFollowingManager" => new SocialRestFollowingManager(context, null), 
			"SP.Social.SocialRestThread" => new SocialRestThread(context, null), 
			"SP.UserProfiles.UserProfile" => new UserProfile(context, null), 
			"SP.UserProfiles.UserProfilePropertiesForUser" => new UserProfilePropertiesForUser(context, null), 
			"SP.UserProfiles.FollowedItem" => new FollowedItem(), 
			"SP.UserProfiles.FollowResult" => new FollowResult(), 
			"SP.UserProfiles.HashTag" => new HashTag(), 
			"SP.Microfeed.MicroBlogEntity" => new MicroBlogEntity(), 
			"SP.Microfeed.MicroBlogEntityCollection" => new MicroBlogEntityCollection(), 
			"SP.Microfeed.MicrofeedPostDefinition" => new MicrofeedPostDefinition(), 
			"SP.Microfeed.MicrofeedDataLink" => new MicrofeedDataLink(), 
			"SP.Microfeed.MicrofeedDataLinkCollection" => new MicrofeedDataLinkCollection(), 
			"SP.Microfeed.MicrofeedDataQuery" => new MicrofeedDataQuery(), 
			"SP.Microfeed.MicrofeedLink" => new MicrofeedLink(), 
			"SP.Microfeed.MicrofeedLinkAction" => new MicrofeedLinkAction(), 
			"SP.Microfeed.MicrofeedPost" => new MicrofeedPost(), 
			"SP.Microfeed.MicrofeedPostCollection" => new MicrofeedPostCollection(), 
			"SP.Microfeed.MicrofeedPostDefinitionNames" => new MicrofeedPostDefinitionNames(), 
			"SP.Microfeed.MicrofeedPostDefinitionNameCollection" => new MicrofeedPostDefinitionNameCollection(), 
			"SP.Microfeed.MicrofeedPostOptions" => new MicrofeedPostOptions(), 
			"SP.Microfeed.MicrofeedRetrievalOptions" => new MicrofeedRetrievalOptions(), 
			"SP.Microfeed.MicrofeedThread" => new MicrofeedThread(), 
			"SP.Microfeed.MicrofeedThreadCollection" => new MicrofeedThreadCollection(), 
			"SP.Microfeed.MicrofeedUserPostCollection" => new MicrofeedUserPostCollection(), 
			"SP.Microfeed.MicrofeedUserPosts" => new MicrofeedUserPosts(), 
			"SP.Social.SocialActor" => new SocialActor(), 
			"SP.Social.SocialActorInfo" => new SocialActorInfo(), 
			"SP.Social.SocialAttachment" => new SocialAttachment(), 
			"SP.Social.SocialAttachmentAction" => new SocialAttachmentAction(), 
			"SP.Social.SocialDataItem" => new SocialDataItem(), 
			"SP.Social.SocialDataOverlay" => new SocialDataOverlay(), 
			"SP.Social.SocialExceptionDetails" => new SocialExceptionDetails(), 
			"SP.Social.SocialFeed" => new SocialFeed(), 
			"SP.Social.SocialFeedOptions" => new SocialFeedOptions(), 
			"SP.Social.SocialLink" => new SocialLink(), 
			"SP.Social.SocialPost" => new SocialPost(), 
			"SP.Social.SocialPostActorInfo" => new SocialPostActorInfo(), 
			"SP.Social.SocialPostCreationData" => new SocialPostCreationData(), 
			"SP.Social.SocialPostDefinitionData" => new SocialPostDefinitionData(), 
			"SP.Social.SocialPostDefinitionDataItem" => new SocialPostDefinitionDataItem(), 
			"SP.Social.SocialPostReference" => new SocialPostReference(), 
			"SP.Social.SocialRestPostCreationData" => new SocialRestPostCreationData(), 
			"SP.Social.SocialThread" => new SocialThread(), 
			_ => null, 
		};
	}
}
