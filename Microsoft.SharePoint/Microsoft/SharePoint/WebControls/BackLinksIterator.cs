using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a templated control to display Back Links for a Wiki Page.
/// </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class BackLinksIterator : FormComponent
{
	public override bool ComponentRequiresPostback => false;

	protected override string DefaultTemplateName => "BackLinksIterator";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Controls.Clear();
		if (ControlTemplate == null)
		{
			throw new ArgumentException(SPResource.GetString("MissingControlTemplate"));
		}
		SPList list = base.List;
		if (list == null)
		{
			throw new SPException(SPResource.GetString("ListGone"));
		}
		SPListItem listItem = ListItem;
		if (listItem.ID == 0)
		{
			throw new SPException(SPResource.GetString("ItemGone"));
		}
		string text = null;
		if (listItem.File != null)
		{
			text = listItem.File.ServerRelativeUrl;
		}
		else
		{
			if (listItem.Folder == null)
			{
				throw new SPException(SPResource.GetString("UnknownError"));
			}
			text = listItem.Folder.ServerRelativeUrl;
		}
		if (listItem.Web == null)
		{
			throw new SPException(SPResource.GetString("NoWebException"));
		}
		string text2 = listItem.Web.ServerRelativeUrl;
		if (text2.EndsWith("/"))
		{
			text2 = text2.Substring(0, text2.Length - 1);
		}
		int length = text2.Length;
		string serverRelativeUrl = list.RootFolder.ServerRelativeUrl;
		int length2 = serverRelativeUrl.Length;
		Hashtable hashtable = new Hashtable();
		SPLinkCollection backwardLinks = listItem.BackwardLinks;
		foreach (SPLink item in backwardLinks)
		{
			string serverRelativeUrl2 = item.ServerRelativeUrl;
			if (hashtable[serverRelativeUrl2] != null)
			{
				continue;
			}
			hashtable[serverRelativeUrl2] = 1;
			if (serverRelativeUrl2 == text || !serverRelativeUrl2.EndsWith(".aspx"))
			{
				continue;
			}
			string text3 = null;
			if (serverRelativeUrl2.StartsWith(serverRelativeUrl + '/'))
			{
				text3 = serverRelativeUrl2.Substring(length2 + 1);
			}
			else
			{
				if (!serverRelativeUrl2.StartsWith(text2 + '/'))
				{
					continue;
				}
				text3 = serverRelativeUrl2.Substring(length + 1);
			}
			string text4 = SPUtility.StripUrlFileExtension(text3);
			if (!string.IsNullOrEmpty(text4))
			{
				TemplateContainer templateContainer = new TemplateContainer();
				Controls.Add(templateContainer);
				ControlTemplate.InstantiateIn(templateContainer);
				HyperLink hyperLink = (HyperLink)templateContainer.FindControl("BackLink");
				if (hyperLink != null)
				{
					hyperLink.NavigateUrl = SPHttpUtility.UrlPathEncode(serverRelativeUrl2, allowHashParameter: false);
					hyperLink.Text = SPHttpUtility.HtmlEncode(text4);
				}
			}
		}
		SQM.DpIncrementOne(SQMDP.DATAID_WIKIINCLINKSPAGE);
	}

	/// <summary>Initializes a new instance of the BackLinksIterator component.</summary>
	public BackLinksIterator()
	{
	}
}
