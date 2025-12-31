using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialAttachment", ServerTypeId = "74C3AAFE-F743-415A-A839-EE0AB0F340A1", ValueObject = true)]
public class SPSocialAttachment
{
	[ClientCallableProperty]
	public SPSocialAttachmentKind AttachmentKind { get; set; }

	[ClientCallableProperty]
	public Uri Uri { get; set; }

	[ClientCallableProperty]
	public string Name { get; set; }

	[ClientCallableProperty]
	public string Description { get; set; }

	[ClientCallableProperty]
	public Uri ContentUri { get; set; }

	[ClientCallableProperty]
	public Uri PreviewUri { get; set; }

	[ClientCallableProperty]
	public uint Length { get; set; }

	[ClientCallableProperty]
	public uint Width { get; set; }

	[ClientCallableProperty]
	public uint Height { get; set; }

	[ClientCallableProperty]
	public uint PreviewWidth { get; set; }

	[ClientCallableProperty]
	public uint PreviewHeight { get; set; }

	[ClientCallableProperty]
	public SPSocialAttachmentAction ClickAction { get; set; }

	public SPSocialAttachment()
	{
	}

	internal SPSocialAttachment(SPMicrofeedLink mfLink)
	{
		AttachmentKind = MicrofeedTypeToAttachmentType(mfLink.LinkType);
		Uri = mfLink.Href;
		PreviewUri = mfLink.PreviewPictureUrl;
		ContentUri = mfLink.ContentUri;
		Name = mfLink.Name;
		Description = mfLink.Description;
		Length = mfLink.Length;
		Width = mfLink.Width;
		Height = mfLink.Height;
		PreviewWidth = mfLink.PreviewWidth;
		PreviewHeight = mfLink.PreviewHeight;
		if (mfLink.ClickAction != null)
		{
			ClickAction = new SPSocialAttachmentAction(mfLink.ClickAction);
		}
	}

	internal SPMicrofeedLink ToMicrofeedLink()
	{
		string mediaHref = MBUtilities.UriToString(Uri);
		string mediaSnippetURI = ((AttachmentKind == SPSocialAttachmentKind.Image) ? null : MBUtilities.UriToString(PreviewUri));
		SPMicrofeedLinkType mediaType = AttachmentTypeToMicrofeedType(AttachmentKind);
		SPMicrofeedLink sPMicrofeedLink = new SPMicrofeedLink(mediaType, Name, mediaHref, Description, mediaSnippetURI, Length);
		sPMicrofeedLink.Width = Width;
		sPMicrofeedLink.Height = Height;
		sPMicrofeedLink.PreviewWidth = PreviewWidth;
		sPMicrofeedLink.PreviewHeight = PreviewHeight;
		sPMicrofeedLink.ContentUri = ContentUri;
		if (ClickAction != null)
		{
			sPMicrofeedLink.ClickAction = ClickAction.ToMicrofeedLinkAction();
		}
		return sPMicrofeedLink;
	}

	internal static SocialAttachment ToClient(SPSocialAttachment attachment)
	{
		if (attachment != null)
		{
			SocialAttachment socialAttachment = new SocialAttachment();
			socialAttachment.AttachmentKind = (SocialAttachmentKind)attachment.AttachmentKind;
			socialAttachment.Uri = MBUtilities.UriToString(attachment.Uri);
			socialAttachment.PreviewUri = MBUtilities.UriToString(attachment.PreviewUri);
			socialAttachment.ContentUri = MBUtilities.UriToString(attachment.ContentUri);
			socialAttachment.Name = attachment.Name;
			socialAttachment.Description = attachment.Description;
			socialAttachment.Length = attachment.Length;
			socialAttachment.Width = attachment.Width;
			socialAttachment.Height = attachment.Height;
			socialAttachment.PreviewWidth = attachment.Width;
			socialAttachment.PreviewHeight = attachment.Height;
			socialAttachment.ClickAction = SPSocialAttachmentAction.ToClient(attachment.ClickAction);
			return socialAttachment;
		}
		return null;
	}

	internal static SPSocialAttachment FromClient(SocialAttachment attachment)
	{
		if (attachment != null)
		{
			SPSocialAttachment sPSocialAttachment = new SPSocialAttachment();
			sPSocialAttachment.AttachmentKind = (SPSocialAttachmentKind)attachment.AttachmentKind;
			sPSocialAttachment.Uri = MBUtilities.StringToUri(attachment.Uri);
			sPSocialAttachment.PreviewUri = MBUtilities.StringToUri(attachment.PreviewUri);
			sPSocialAttachment.ContentUri = MBUtilities.StringToUri(attachment.ContentUri);
			sPSocialAttachment.Name = attachment.Name;
			sPSocialAttachment.Description = attachment.Description;
			sPSocialAttachment.Length = attachment.Length;
			sPSocialAttachment.Width = attachment.Width;
			sPSocialAttachment.Height = attachment.Height;
			sPSocialAttachment.PreviewWidth = attachment.PreviewWidth;
			sPSocialAttachment.PreviewHeight = attachment.PreviewHeight;
			sPSocialAttachment.ClickAction = SPSocialAttachmentAction.FromClient(attachment.ClickAction);
			return sPSocialAttachment;
		}
		return null;
	}

	internal static SPSocialAttachmentKind MicrofeedTypeToAttachmentType(SPMicrofeedLinkType type)
	{
		return type switch
		{
			SPMicrofeedLinkType.Movie => SPSocialAttachmentKind.Video, 
			SPMicrofeedLinkType.Document => SPSocialAttachmentKind.Document, 
			_ => SPSocialAttachmentKind.Image, 
		};
	}

	internal static SPMicrofeedLinkType AttachmentTypeToMicrofeedType(SPSocialAttachmentKind type)
	{
		return type switch
		{
			SPSocialAttachmentKind.Video => SPMicrofeedLinkType.Movie, 
			SPSocialAttachmentKind.Document => SPMicrofeedLinkType.Document, 
			_ => SPMicrofeedLinkType.Image, 
		};
	}
}
