using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialActor", ServerTypeId = "A9A8B6CF-B696-4DBC-BD62-B78D45149EB1", ValueObject = true)]
public class SPSocialActor
{
	[ClientCallableProperty(SetProperty = false)]
	public SPSocialActorType ActorType { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Id { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri Uri { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Name { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IsFollowed { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialStatusCode Status { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool CanFollow { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri ImageUri { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string AccountName { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string EmailAddress { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Title { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public string StatusText { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri PersonalSiteUri { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri FollowedContentUri { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri ContentUri { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri LibraryUri { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	public Guid TagGuid { get; private set; }

	private SPSocialActor()
	{
	}

	internal SPSocialActor(MicroBlogEntity mbEntity)
	{
		Id = mbEntity.Identifier;
		Uri = mbEntity.EntityURI;
		Name = mbEntity.DisplayName;
		IsFollowed = mbEntity.IsFollowedByMe;
		Status = SPSocialException.TranslateStatusCode(mbEntity.Status);
		CanFollow = mbEntity.CanFollow;
		switch (mbEntity.EntityType)
		{
		case MicroBlogEntityType.User:
			ActorType = SPSocialActorType.User;
			ImageUri = mbEntity.PictureURI;
			AccountName = mbEntity.AccountName;
			EmailAddress = mbEntity.Email;
			Title = mbEntity.Title;
			StatusText = mbEntity.LatestPost;
			PersonalSiteUri = mbEntity.PersonalURI;
			FollowedContentUri = mbEntity.FollowedContentURI;
			break;
		case MicroBlogEntityType.Document:
			ActorType = SPSocialActorType.Document;
			ImageUri = mbEntity.PictureURI;
			ContentUri = mbEntity.EntityURI;
			LibraryUri = mbEntity.LibraryUri;
			break;
		case MicroBlogEntityType.Site:
			ActorType = SPSocialActorType.Site;
			ImageUri = mbEntity.PictureURI;
			ContentUri = mbEntity.PersonalURI;
			break;
		case MicroBlogEntityType.Tag:
			ActorType = SPSocialActorType.Tag;
			TagGuid = Guid.Parse(mbEntity.AccountName);
			break;
		}
	}

	internal static SPSocialActor FromClient(SocialActor actor)
	{
		if (actor != null)
		{
			SPSocialActor sPSocialActor = new SPSocialActor();
			sPSocialActor.ActorType = (SPSocialActorType)actor.ActorType;
			sPSocialActor.Id = actor.Id;
			sPSocialActor.Uri = MBUtilities.StringToUri(actor.Uri);
			sPSocialActor.Name = actor.Name;
			sPSocialActor.IsFollowed = actor.IsFollowed;
			sPSocialActor.Status = (SPSocialStatusCode)actor.Status;
			sPSocialActor.ImageUri = MBUtilities.StringToUri(actor.ImageUri);
			sPSocialActor.AccountName = actor.AccountName;
			sPSocialActor.EmailAddress = actor.EmailAddress;
			sPSocialActor.Title = actor.Title;
			sPSocialActor.StatusText = actor.StatusText;
			sPSocialActor.PersonalSiteUri = MBUtilities.StringToUri(actor.PersonalSiteUri);
			sPSocialActor.CanFollow = actor.CanFollow;
			sPSocialActor.FollowedContentUri = MBUtilities.StringToUri(actor.FollowedContentUri);
			sPSocialActor.ContentUri = MBUtilities.StringToUri(actor.ContentUri);
			sPSocialActor.LibraryUri = MBUtilities.StringToUri(actor.LibraryUri);
			sPSocialActor.TagGuid = actor.TagGuid;
			return sPSocialActor;
		}
		return null;
	}

	internal static SPSocialActor FromEntity(MicroBlogEntity mbEntity)
	{
		if (!(mbEntity == null))
		{
			return new SPSocialActor(mbEntity);
		}
		return null;
	}
}
