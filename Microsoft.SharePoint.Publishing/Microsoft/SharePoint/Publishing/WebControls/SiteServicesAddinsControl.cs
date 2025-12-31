using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SiteServicesAddinsControl : Control
{
	private Dictionary<string, string> addinsNamespaceDictionary = new Dictionary<string, string>();

	private StringBuilder addinsHeaderScript = new StringBuilder();

	private StringBuilder addinsHtmlStartBody = new StringBuilder();

	private StringBuilder addinsHtmlEndBody = new StringBuilder();

	private StringBuilder addinsMetatags = new StringBuilder();

	private static bool IsValidToExecute
	{
		get
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(SPContext.Current.Web);
			if (SPContext.Current.List == null)
			{
				return publishingWeb.PagesListId == SPContext.Current.ListId;
			}
			return true;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (!IsValidToExecute)
		{
			return;
		}
		using (new SPMonitoredScope("SiteServicesAddinsControl.OnLoad", 5u, new SPSqlQueryCounter(0)))
		{
			List<AddinSettings> allCachedSettings = SiteServicesAddins.GetAllCachedSettings(SPContext.Current.Site);
			if (allCachedSettings == null)
			{
				return;
			}
			foreach (AddinSettings item in allCachedSettings)
			{
				if (item.Enabled)
				{
					addinsMetatags.Append(SiteServicesAddins.GetMetaTags(SPContext.Current, item));
					if (item.Namespace != null && item.Namespace.Trim().Length > 0)
					{
						PopulateAddinNamespace(item.Namespace.Trim());
					}
					if (item.HeadScript != null && item.HeadScript.Trim().Length > 0)
					{
						addinsHeaderScript.AppendLine(item.HeadScript.Trim());
					}
					if (item.HtmlStartBody != null && item.HtmlStartBody.Trim().Length > 0)
					{
						addinsHtmlStartBody.AppendLine(item.HtmlStartBody.Trim());
					}
					if (item.HtmlEndBody != null && item.HtmlEndBody.Trim().Length > 0)
					{
						addinsHtmlEndBody.AppendLine(item.HtmlEndBody.Trim());
					}
				}
			}
			Page.InitComplete += InjectHtmlScript;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		SetAppInstalledFlag();
	}

	private void InjectHtmlScript(object sender, EventArgs e)
	{
		if (Page == null || Page.Master == null)
		{
			return;
		}
		if (!(FindSharepointFormRecursive(Page.Master) is SharePointForm sharePointForm))
		{
			ULS.SendTraceTag(1960065u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "SiteServicesAddinsControl.InitComplete: SharepointForm is not found, master page injection will not be executed.");
			return;
		}
		int num = FindBodyScriptInsertPosition(sharePointForm);
		if (num < 0)
		{
			return;
		}
		if (addinsHtmlStartBody.Length != 0)
		{
			sharePointForm.Parent.Controls.AddAt(num, new LiteralControl
			{
				Text = addinsHtmlStartBody.ToString()
			});
		}
		if (sharePointForm.Parent.Controls.Count > 0 && addinsHtmlEndBody.Length != 0)
		{
			sharePointForm.Parent.Controls.AddAt(checked(sharePointForm.Parent.Controls.Count - 1), new LiteralControl
			{
				Text = addinsHtmlEndBody.ToString()
			});
		}
		if (addinsMetatags.Length != 0)
		{
			Page.Header.Controls.AddAt(0, new LiteralControl
			{
				Text = addinsMetatags.ToString()
			});
		}
		if (addinsHeaderScript.Length != 0)
		{
			Page.Header.Controls.Add(new LiteralControl
			{
				Text = addinsHeaderScript.ToString()
			});
		}
		if (addinsNamespaceDictionary.Count == 0 || !(Page.Master.FindControl("SPHtmlTag") is SPHtmlTag sPHtmlTag))
		{
			return;
		}
		foreach (KeyValuePair<string, string> item in addinsNamespaceDictionary)
		{
			sPHtmlTag.Attributes.Add(item.Key, item.Value);
		}
	}

	private Control FindSharepointFormRecursive(Control control)
	{
		if (control is SharePointForm)
		{
			return control;
		}
		foreach (Control control4 in control.Controls)
		{
			Control control3 = FindSharepointFormRecursive(control4);
			if (control3 != null)
			{
				return control3;
			}
		}
		return null;
	}

	private static int FindBodyScriptInsertPosition(SharePointForm sharepointForm)
	{
		int num = 0;
		foreach (object control in sharepointForm.Parent.Controls)
		{
			if (control is SharePointForm)
			{
				return num;
			}
			num = checked(num + 1);
		}
		return -1;
	}

	private void PopulateAddinNamespace(string addinNamespace)
	{
		List<string> list = new List<string>();
		string[] array = addinNamespace.Split('=');
		string[] array2 = array;
		foreach (string text in array2)
		{
			char[] separator = new char[3] { ' ', '\r', '\n' };
			string[] collection = text.Split(separator, 2, StringSplitOptions.RemoveEmptyEntries);
			list.AddRange(collection);
		}
		checked
		{
			for (int j = 0; j < unchecked(list.Count / 2); j++)
			{
				if (!addinsNamespaceDictionary.ContainsKey(list[2 * j]))
				{
					addinsNamespaceDictionary.Add(list[2 * j], list[2 * j + 1].Trim('"'));
				}
			}
		}
	}

	private void SetAppInstalledFlag()
	{
		if (SPContext.Current.FormContext.FormMode != SPControlMode.Edit)
		{
			return;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "<Where><Eq><FieldRef Name='Group'/><Value Type='Text'>{0}</Value></Eq></Where>", new object[1] { SiteServicesAddinsDefines.SiteServicesAddinsSocialPluginWebPartsGroup });
		SPQuery query = sPQuery;
		SPList catalog = SPContext.Current.Site.RootWeb.GetCatalog(SPListTemplateType.WebPartCatalog);
		SPListItemCollection items = catalog.GetItems(query);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && current.CommandUIVisible)
		{
			if (items != null && items.Count > 0)
			{
				current.TrimById("Ribbon.EditingTools.CPInsert.Social.GetSocialApps");
			}
			else
			{
				current.TrimById("Ribbon.EditingTools.CPInsert.Social.SocialPlugins");
			}
		}
	}
}
