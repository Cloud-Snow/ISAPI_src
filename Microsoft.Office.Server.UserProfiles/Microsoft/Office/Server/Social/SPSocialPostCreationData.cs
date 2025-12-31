using System;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostCreationData", ServerTypeId = "2830DD33-271E-4091-A211-E88988E16B03", ValueObject = true)]
public class SPSocialPostCreationData
{
	[ClientCallableProperty]
	public SPSocialLink Source { get; set; }

	[ClientCallableProperty]
	public bool UpdateStatusText { get; set; }

	[ClientCallableProperty]
	public string ContentText { get; set; }

	[ClientCallableProperty]
	public SPSocialDataItem[] ContentItems { get; set; }

	[ClientCallableProperty]
	public SPSocialAttachment Attachment { get; set; }

	[ClientCallableProperty]
	public Uri[] SecurityUris { get; set; }

	[ClientCallableProperty]
	public SPSocialPostDefinitionData DefinitionData { get; set; }

	internal bool SkipPostSourceUriValidation { get; set; }

	internal SPMicrofeedPostOptions ToMicrofeedPostOptions()
	{
		SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
		if (Source != null)
		{
			sPMicrofeedPostOptions.PostSource = Source.Text;
			sPMicrofeedPostOptions.PostSourceUri = Source.Uri;
		}
		sPMicrofeedPostOptions.UpdateStatusText = UpdateStatusText;
		checked
		{
			if (string.IsNullOrEmpty(ContentText))
			{
				sPMicrofeedPostOptions.Content = ContentText;
			}
			else
			{
				SPSocialDataItem[] array = ContentItems ?? new SPSocialDataItem[0];
				string[] array2 = array.Select((SPSocialDataItem item) => Guid.NewGuid().ToString()).ToArray();
				try
				{
					sPMicrofeedPostOptions.Content = string.Format(CultureInfo.InvariantCulture, ContentText, array2);
				}
				catch (FormatException)
				{
					sPMicrofeedPostOptions.Content = ContentText;
					array2 = array.Select((SPSocialDataItem item, int index) => "{" + index + "}").ToArray();
				}
				for (int num = 0; num < array.Length; num++)
				{
					sPMicrofeedPostOptions.DataLinks.Add(array[num].ToMicrofeedDataLink(num, array2[num]));
				}
			}
			if (Attachment != null)
			{
				sPMicrofeedPostOptions.MediaLink = Attachment.ToMicrofeedLink();
			}
			if (SecurityUris != null)
			{
				if (SecurityUris.Length > 1)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.Only_One_ContentUri_Allowed_Per_Post);
				}
				if (SecurityUris.Length > 0)
				{
					sPMicrofeedPostOptions.ContentUri = SecurityUris[0];
				}
			}
			if (DefinitionData != null)
			{
				sPMicrofeedPostOptions.DefinitionName = DefinitionData.Name;
				if (DefinitionData.Items != null)
				{
					for (int num2 = 0; num2 < DefinitionData.Items.Length; num2++)
					{
						sPMicrofeedPostOptions.DataLinks.Add(DefinitionData.Items[num2].ToMicrofeedDataLink(num2));
					}
				}
			}
			sPMicrofeedPostOptions.SkipPostSourceUriValidation = SkipPostSourceUriValidation;
			return sPMicrofeedPostOptions;
		}
	}

	internal static SocialPostCreationData ToClient(SPSocialPostCreationData creationData)
	{
		if (creationData != null)
		{
			SocialPostCreationData socialPostCreationData = new SocialPostCreationData();
			socialPostCreationData.Source = SPSocialLink.ToClient(creationData.Source);
			socialPostCreationData.ContentText = creationData.ContentText;
			socialPostCreationData.ContentItems = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(creationData.ContentItems, SPSocialDataItem.ToClient);
			socialPostCreationData.Attachment = SPSocialAttachment.ToClient(creationData.Attachment);
			socialPostCreationData.SecurityUris = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(creationData.SecurityUris, MBUtilities.UriToString);
			socialPostCreationData.DefinitionData = SPSocialPostDefinitionData.ToClient(creationData.DefinitionData);
			return socialPostCreationData;
		}
		return null;
	}
}
