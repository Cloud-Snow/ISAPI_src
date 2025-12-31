using System;

namespace Microsoft.Office.Server.Social;

internal class SPSocialLinkPreviewManager
{
	private const int descriptionLengthLimit = 150;

	private const string truncationString = " ...";

	private static Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator[] previewers = new Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator[2]
	{
		new Microsoft.Office.Server.Social.YoutubePreviewGenerator(),
		new Microsoft.Office.Server.Social.SharepointPreviewer()
	};

	private static char[] trimCharacters = new char[3] { ' ', '\n', '\r' };

	private static void truncateDescription(SPSocialAttachment preview)
	{
		if (preview != null && preview.Description != null && preview.Description.Length > 150)
		{
			preview.Description = preview.Description.Substring(0, checked(150 - " ...".Length)).TrimEnd(trimCharacters) + " ...";
		}
	}

	internal static SPSocialAttachment GeneratePreview(Uri url)
	{
		SPSocialAttachment sPSocialAttachment = null;
		Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator[] array = previewers;
		foreach (Microsoft.Office.Server.Social.ISocialLinkPreviewGenerator socialLinkPreviewGenerator in array)
		{
			if (socialLinkPreviewGenerator.CanHandleUrl(url))
			{
				bool tryOtherPreviewers = true;
				sPSocialAttachment = socialLinkPreviewGenerator.TryGeneratePreview(url, out tryOtherPreviewers);
				if (sPSocialAttachment != null || !tryOtherPreviewers)
				{
					break;
				}
			}
		}
		truncateDescription(sPSocialAttachment);
		return sPSocialAttachment;
	}
}
