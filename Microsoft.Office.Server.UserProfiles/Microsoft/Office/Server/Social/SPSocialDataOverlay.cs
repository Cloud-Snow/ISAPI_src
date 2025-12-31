using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialDataOverlay", ServerTypeId = "154BD33E-3BEA-40D6-B869-CAC54A473FE7", ValueObject = true)]
public class SPSocialDataOverlay
{
	[ClientCallableProperty(SetProperty = false)]
	public SPSocialDataOverlayType OverlayType { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int Index { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int Length { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri LinkUri { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int[] ActorIndexes { get; internal set; }

	internal SPSocialDataOverlay()
	{
		ActorIndexes = new int[0];
	}

	internal static SPSocialDataOverlay FromClient(SocialDataOverlay overlay)
	{
		if (overlay != null)
		{
			SPSocialDataOverlay sPSocialDataOverlay = new SPSocialDataOverlay();
			sPSocialDataOverlay.OverlayType = (SPSocialDataOverlayType)overlay.OverlayType;
			sPSocialDataOverlay.Index = overlay.Index;
			sPSocialDataOverlay.Length = overlay.Length;
			sPSocialDataOverlay.LinkUri = MBUtilities.StringToUri(overlay.LinkUri);
			sPSocialDataOverlay.ActorIndexes = overlay.ActorIndexes;
			return sPSocialDataOverlay;
		}
		return null;
	}
}
