using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialAttachmentAction", ServerTypeId = "CC022F3A-BF54-45EC-B6E9-8E2CDD9D0924", ValueObject = true)]
public class SPSocialAttachmentAction
{
	[ClientCallableProperty]
	public SPSocialAttachmentActionKind ActionKind { get; set; }

	[ClientCallableProperty]
	public Uri ActionUri { get; set; }

	[ClientCallableProperty]
	public uint Width { get; set; }

	[ClientCallableProperty]
	public uint Height { get; set; }

	public SPSocialAttachmentAction()
	{
	}

	internal SPSocialAttachmentAction(SPMicrofeedLinkAction mfAction)
	{
		ActionKind = (SPSocialAttachmentActionKind)mfAction.Kind;
		ActionUri = mfAction.ActionUri;
		Width = mfAction.Width;
		Height = mfAction.Height;
	}

	internal SPMicrofeedLinkAction ToMicrofeedLinkAction()
	{
		SPMicrofeedLinkAction sPMicrofeedLinkAction = new SPMicrofeedLinkAction();
		sPMicrofeedLinkAction.Kind = (SPMicrofeedLinkActionKind)ActionKind;
		sPMicrofeedLinkAction.ActionUri = ActionUri;
		sPMicrofeedLinkAction.Width = Width;
		sPMicrofeedLinkAction.Height = Height;
		return sPMicrofeedLinkAction;
	}

	internal static SocialAttachmentAction ToClient(SPSocialAttachmentAction action)
	{
		if (action != null)
		{
			SocialAttachmentAction socialAttachmentAction = new SocialAttachmentAction();
			socialAttachmentAction.ActionKind = (SocialAttachmentActionKind)action.ActionKind;
			socialAttachmentAction.ActionUri = MBUtilities.UriToString(action.ActionUri);
			socialAttachmentAction.Width = action.Width;
			socialAttachmentAction.Height = action.Height;
			return socialAttachmentAction;
		}
		return null;
	}

	internal static SPSocialAttachmentAction FromClient(SocialAttachmentAction action)
	{
		if (action != null)
		{
			SPSocialAttachmentAction sPSocialAttachmentAction = new SPSocialAttachmentAction();
			sPSocialAttachmentAction.ActionKind = (SPSocialAttachmentActionKind)action.ActionKind;
			sPSocialAttachmentAction.ActionUri = MBUtilities.StringToUri(action.ActionUri);
			sPSocialAttachmentAction.Width = action.Width;
			sPSocialAttachmentAction.Height = action.Height;
			return sPSocialAttachmentAction;
		}
		return null;
	}
}
