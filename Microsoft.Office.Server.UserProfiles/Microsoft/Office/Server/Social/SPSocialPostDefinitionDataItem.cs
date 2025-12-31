using System;
using System.Globalization;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostDefinitionDataItem", ServerTypeId = "C818A4F0-DB17-4E56-B741-4F473C108647", ValueObject = true)]
public class SPSocialPostDefinitionDataItem
{
	[ClientCallableProperty]
	public SPSocialPostDefinitionDataItemType ItemType { get; set; }

	[ClientCallableProperty]
	public string PlaceholderName { get; set; }

	[ClientCallableProperty]
	public string Text { get; set; }

	[ClientCallableProperty]
	public string AccountName { get; set; }

	[ClientCallableProperty]
	public Uri Uri { get; set; }

	[ClientCallableProperty]
	public Guid TagGuid { get; set; }

	internal SPMicrofeedDataLink ToMicrofeedDataLink(int index)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = new SPMicrofeedDataLink();
		sPMicrofeedDataLink.PlaceHolderName = PlaceholderName;
		sPMicrofeedDataLink.Name = Text;
		SPMicrofeedDataLink sPMicrofeedDataLink2 = sPMicrofeedDataLink;
		switch (ItemType)
		{
		case SPSocialPostDefinitionDataItemType.User:
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.User;
			sPMicrofeedDataLink2.AccountName = AccountName;
			break;
		case SPSocialPostDefinitionDataItemType.Document:
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.Document;
			sPMicrofeedDataLink2.UriValue = Uri;
			break;
		case SPSocialPostDefinitionDataItemType.Site:
		case SPSocialPostDefinitionDataItemType.Link:
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.Uri;
			sPMicrofeedDataLink2.UriValue = Uri;
			break;
		case SPSocialPostDefinitionDataItemType.Tag:
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.Tag;
			sPMicrofeedDataLink2.UniqueId = TagGuid;
			break;
		case SPSocialPostDefinitionDataItemType.Text:
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.String;
			sPMicrofeedDataLink2.StringValue = Text;
			break;
		default:
			throw new ArgumentOutOfRangeException(string.Format(CultureInfo.InvariantCulture, "creationData.DefinitionData.Items[{0}].ItemType", new object[1] { index }));
		}
		return sPMicrofeedDataLink2;
	}

	internal static SocialPostDefinitionDataItem ToClient(SPSocialPostDefinitionDataItem item)
	{
		if (item != null)
		{
			SocialPostDefinitionDataItem socialPostDefinitionDataItem = new SocialPostDefinitionDataItem();
			socialPostDefinitionDataItem.ItemType = (SocialPostDefinitionDataItemType)item.ItemType;
			socialPostDefinitionDataItem.PlaceholderName = item.PlaceholderName;
			socialPostDefinitionDataItem.Text = item.Text;
			socialPostDefinitionDataItem.AccountName = item.AccountName;
			socialPostDefinitionDataItem.Uri = MBUtilities.UriToString(item.Uri);
			socialPostDefinitionDataItem.TagGuid = item.TagGuid;
			return socialPostDefinitionDataItem;
		}
		return null;
	}
}
