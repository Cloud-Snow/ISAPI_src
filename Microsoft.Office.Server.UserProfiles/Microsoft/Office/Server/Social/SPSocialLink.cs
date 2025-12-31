using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialLink", ServerTypeId = "31B25401-CEC9-496E-A758-B0B280C1711E", ValueObject = true)]
public class SPSocialLink
{
	[ClientCallableProperty]
	public Uri Uri { get; set; }

	[ClientCallableProperty]
	public string Text { get; set; }

	internal static SocialLink ToClient(SPSocialLink link)
	{
		if (link != null)
		{
			SocialLink socialLink = new SocialLink();
			socialLink.Uri = MBUtilities.UriToString(link.Uri);
			socialLink.Text = link.Text;
			return socialLink;
		}
		return null;
	}

	internal static SPSocialLink FromClient(SocialLink link)
	{
		if (link != null)
		{
			SPSocialLink sPSocialLink = new SPSocialLink();
			sPSocialLink.Uri = MBUtilities.StringToUri(link.Uri, UriKind.RelativeOrAbsolute);
			sPSocialLink.Text = link.Text;
			return sPSocialLink;
		}
		return null;
	}
}
