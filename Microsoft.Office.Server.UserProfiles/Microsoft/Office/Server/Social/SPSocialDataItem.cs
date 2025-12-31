using System;
using System.Globalization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialDataItem", ServerTypeId = "F6AEF1D2-6189-4848-9F6C-C4CCCF4D548D", ValueObject = true)]
public class SPSocialDataItem
{
	[ClientCallableProperty]
	public SPSocialDataItemType ItemType { get; set; }

	[ClientCallableProperty]
	public string Text { get; set; }

	[ClientCallableProperty]
	public string AccountName { get; set; }

	[ClientCallableProperty]
	public Uri Uri { get; set; }

	[ClientCallableProperty]
	public Guid TagGuid { get; set; }

	internal SPMicrofeedDataLink ToMicrofeedDataLink(int index, string placeholder)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = new SPMicrofeedDataLink();
		sPMicrofeedDataLink.PlaceHolderName = placeholder;
		SPMicrofeedDataLink sPMicrofeedDataLink2 = sPMicrofeedDataLink;
		switch (ItemType)
		{
		case SPSocialDataItemType.User:
			ValidateUser(index);
			sPMicrofeedDataLink2.Name = Text;
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.User;
			sPMicrofeedDataLink2.StringValue = AccountName;
			break;
		case SPSocialDataItemType.Document:
			ValidateUri(index);
			sPMicrofeedDataLink2.Name = ((!string.IsNullOrEmpty(Text)) ? Text : MBUtilities.UriToString(Uri));
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.Document;
			sPMicrofeedDataLink2.UriValue = Uri;
			break;
		case SPSocialDataItemType.Tag:
			ValidateTag(index);
			sPMicrofeedDataLink2.Name = Text;
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.Tag;
			sPMicrofeedDataLink2.UniqueId = TagGuid;
			break;
		case SPSocialDataItemType.Site:
		case SPSocialDataItemType.Link:
			ValidateUri(index);
			sPMicrofeedDataLink2.Name = ((!string.IsNullOrEmpty(Text)) ? Text : MBUtilities.UriToString(Uri));
			sPMicrofeedDataLink2.DataLinkType = SPMicrofeedDataLinkTypes.Uri;
			sPMicrofeedDataLink2.UriValue = Uri;
			break;
		default:
			throw new ArgumentOutOfRangeException(string.Format(CultureInfo.InvariantCulture, "creationData.ContentItems[{0}].ItemType", new object[1] { index }));
		}
		return sPMicrofeedDataLink2;
	}

	internal static SocialDataItem ToClient(SPSocialDataItem item)
	{
		if (item != null)
		{
			SocialDataItem socialDataItem = new SocialDataItem();
			socialDataItem.ItemType = (SocialDataItemType)item.ItemType;
			socialDataItem.Text = item.Text;
			socialDataItem.AccountName = item.AccountName;
			socialDataItem.Uri = MBUtilities.UriToString(item.Uri);
			socialDataItem.TagGuid = item.TagGuid;
			return socialDataItem;
		}
		return null;
	}

	private void ValidateUser(int index)
	{
		if (string.IsNullOrEmpty(AccountName))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), string.Format(CultureInfo.InvariantCulture, "creationData.ContentItems[{0}].AccountName", new object[1] { index }));
		}
	}

	private void ValidateUri(int index)
	{
		if (Uri == null)
		{
			throw new ArgumentNullException(string.Format(CultureInfo.InvariantCulture, "creationData.ContentItems[{0}].Uri", new object[1] { index }));
		}
	}

	private void ValidateTag(int index)
	{
		if (string.IsNullOrEmpty(Text))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), string.Format(CultureInfo.InvariantCulture, "creationData.ContentItems[{0}].Text", new object[1] { index }));
		}
	}
}
