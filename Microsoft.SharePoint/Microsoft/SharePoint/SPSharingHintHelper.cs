using System.Collections.Generic;
using System.Text;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

internal static class SPSharingHintHelper
{
	internal static string GetNewHashIfDirty(SPListItem targetListItem, SPFieldUserValueCollection cachedSharedWithUsers, List<SPObjectSharingInformationUser> completeSharedWithUsers, string sharingHintHashFieldInternalName)
	{
		if (targetListItem == null || completeSharedWithUsers == null || cachedSharedWithUsers == null || sharingHintHashFieldInternalName == null || sharingHintHashFieldInternalName.Length == 0)
		{
			ULS.SendTraceTag(7094627u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Monitorable, "SPSharingHintHelper.GetNewHashIfDirty: Failed to get new hash for list item '{0}'.", targetListItem.Url);
		}
		else
		{
			object obj = targetListItem[sharingHintHashFieldInternalName];
			string strA = obj as string;
			string text = CreateSharingHintHash(completeSharedWithUsers, cachedSharedWithUsers);
			if (string.Compare(strA, text, ignoreCase: true) != 0)
			{
				return text;
			}
		}
		return "";
	}

	private static string CreateSharingHintHash(List<SPObjectSharingInformationUser> completeSharedWithUsers, SPFieldUserValueCollection cachedSharedWithUsers)
	{
		if (completeSharedWithUsers == null || cachedSharedWithUsers == null)
		{
			return "";
		}
		int count = completeSharedWithUsers.Count;
		int count2 = cachedSharedWithUsers.Count;
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < count; i++)
		{
			stringBuilder.Append(FormatStringForHash(completeSharedWithUsers[i].User.ID.ToString()));
			if (i != count - 1)
			{
				stringBuilder.Append(";");
			}
		}
		if (count2 > 0)
		{
			stringBuilder.Append(";");
		}
		for (int j = 0; j < count2; j++)
		{
			stringBuilder.Append(FormatStringForHash(cachedSharedWithUsers[j].User.ID.ToString()));
			if (j != count2 - 1)
			{
				stringBuilder.Append(";");
			}
		}
		string text = stringBuilder.ToString();
		if (string.IsNullOrEmpty(text))
		{
			return "0;";
		}
		return text.GetHashCode().ToString();
	}

	private static string FormatStringForHash(string stringToFormat)
	{
		if (string.IsNullOrEmpty(stringToFormat))
		{
			return "0;";
		}
		return stringToFormat.Length + ";" + stringToFormat;
	}
}
