using System;
using System.IO;
using System.Text;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.SharePoint.Utilities;

internal static class ShortcutLinkUtilities
{
	internal const string ShortcutTargetFieldName = "_ShortcutUrl";

	internal static bool IsShortcutLink(string shortcutPath)
	{
		if (string.IsNullOrEmpty(shortcutPath))
		{
			return false;
		}
		if (!shortcutPath.EndsWith(".lnk", StringComparison.OrdinalIgnoreCase) && !shortcutPath.EndsWith(".url", StringComparison.OrdinalIgnoreCase))
		{
			return shortcutPath.EndsWith(".weburl", StringComparison.OrdinalIgnoreCase);
		}
		return true;
	}

	internal static void UpdateIfShortcutLink(SPFile file)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ShortcutLink))
		{
			return;
		}
		try
		{
			if (IsShortcutLink(file.Url))
			{
				UpdateShortcutLinkField(file.Item);
			}
		}
		catch (Exception)
		{
			ULS.SendTraceTag(8722203u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Could not update shortcut");
		}
	}

	internal static string UpdateShortcutLinkField(SPListItem item)
	{
		ULS.SendTraceTag(8722204u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Parsing shortcut on item {0}", item.Url);
		string shortcutPath = ParseShortcutFile(item);
		ULS.SendTraceTag(8722205u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Saving shortcut on item {0}", item.Url);
		try
		{
			SPSecurity.RunWithElevatedSiteAndWeb(item.Web, delegate(SPSite elevatedSite, SPWeb elevatedWeb)
			{
				SPSecurity.RunWithAllowUnsafeUpdates(elevatedWeb, delegate
				{
					SPListItem listItem = elevatedWeb.GetListItem(item.Url);
					EnsureShortcutTargetField(listItem.ParentList);
					listItem["_ShortcutUrl"] = shortcutPath;
					listItem.Update();
				});
			});
		}
		catch (Exception)
		{
			ULS.SendTraceTag(8722206u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Could not save shortcut on {0}", shortcutPath);
		}
		return shortcutPath;
	}

	internal static string GetShortcutLinkFromField(SPListItem item)
	{
		if (item != null && item.ParentList.Fields.ContainsField("_ShortcutUrl"))
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue((string)item["_ShortcutUrl"]);
			return sPFieldUrlValue.Url;
		}
		return null;
	}

	internal static string GetShortcutLink(string shortcutPath)
	{
		try
		{
			ULS.SendTraceTag(8722207u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Found shortcut file {0}", shortcutPath);
			SPListItem listItem = SPContext.Current.Web.GetListItem(shortcutPath);
			if (listItem == null)
			{
				return shortcutPath;
			}
			string text = GetShortcutLinkFromField(listItem);
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(8722208u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Shortcut missing on item {0}", shortcutPath);
				text = UpdateShortcutLinkField(listItem);
			}
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
			return shortcutPath;
		}
		catch (Exception)
		{
			ULS.SendTraceTag(8722209u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Could not process shortcut {0}", shortcutPath);
			return shortcutPath;
		}
	}

	private static void EnsureShortcutTargetField(SPList list)
	{
		if (!list.Fields.ContainsField("_ShortcutUrl"))
		{
			ULS.SendTraceTag(8722210u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Shortcut column missing on file {0}.", list.ParentWeb.ServerRelativeUrl + list.RootFolder.Url);
			AddShortcutTargetField(list);
		}
	}

	private static void AddShortcutTargetField(SPList list)
	{
		if (list == null)
		{
			ULS.SendTraceTag(8722211u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "List can not be null.");
			throw new ArgumentNullException("list");
		}
		try
		{
			ULS.SendTraceTag(8722240u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Adding shortcut target column to {0}.", list.ParentWeb.ServerRelativeUrl + list.RootFolder.Url);
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<Field");
			stringBuilder.Append(" DisplayName=\"" + SPHttpUtility.XmlValueEncode("_ShortcutUrl") + "\"");
			stringBuilder.Append(" Type=\"" + SPHttpUtility.XmlValueEncode(SPFieldType.URL.ToString()) + "\"");
			stringBuilder.Append(" Name=\"" + SPHttpUtility.XmlValueEncode("_ShortcutUrl") + "\"");
			stringBuilder.Append(" Indexed=\"FALSE\"");
			stringBuilder.Append(" Required=\"FALSE\"");
			stringBuilder.Append(" Hidden=\"TRUE\"");
			stringBuilder.Append(" ReadOnlyField=\"TRUE\"");
			stringBuilder.Append(" ShowInEditForm=\"FALSE\"");
			stringBuilder.Append(" ShowInDisplayForm=\"FALSE\"");
			stringBuilder.Append(" />");
			list.Fields.AddFieldAsXml(stringBuilder.ToString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8722241u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Unexpected error occured while ensuring shortcut targetfield.", ex);
		}
	}

	private static string ParseShortcutFile(SPListItem item)
	{
		SPFile file = item.File;
		if (file != null)
		{
			using Stream stream = file.OpenBinaryStream();
			using StreamReader streamReader = new StreamReader(stream);
			string text;
			while ((text = streamReader.ReadLine()) != null)
			{
				if (text.StartsWith("URL=", StringComparison.OrdinalIgnoreCase))
				{
					return text.Substring(4);
				}
			}
		}
		return null;
	}
}
