using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CmsSlwpSortLinks : UnsecuredLayoutsPageBase
{
	protected HierarchicalListBox navigationChildren;

	protected PlaceHolder placeHolderHeaderPageTitle;

	protected override void OnInit(EventArgs e)
	{
		ULS.Initialize();
		ULS.SendTraceTag(926431601u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpSortLinks.OnInit");
		base.OnInit(e);
		registerForEvents();
	}

	protected override void OnLoad(EventArgs e)
	{
		ULS.SendTraceTag(926431602u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpSortLinks.OnLoad");
		base.OnLoad(e);
		placeHolderHeaderPageTitle.Controls.Add(new LiteralControl(Resources.GetString("SlwpSortLinksTitleText")));
		if (!base.IsPostBack)
		{
			SPPageContentManager.RegisterHiddenField(Page, "SummaryLinkValue", "");
			postbackSummaryLinkValueFromClient();
		}
		else
		{
			SummaryLinkFieldValue summaryLinkValue = getSummaryLinkValue();
			InitializeNavigationEditSort(summaryLinkValue);
			SPPageContentManager.RegisterHiddenField(Page, "SummaryLinkValue", summaryLinkValue.ToString());
		}
	}

	private void registerForEvents()
	{
		ULS.SendTraceTag(926431603u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpSortLinks.registerForEvents");
		((DialogMaster)Page.Master).OkButton.Click += BtnCmsSlwpSortLinksOkClick;
	}

	protected void BtnCmsSlwpSortLinksOkClick(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(926431604u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CmsSlwpSortLinks: Page.IsValid is false");
			return;
		}
		string script = "setModalDialogReturnValue(window,\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(getReturnValue()) + "\"); window.close();";
		SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpAddEditLink), "CmsSlwpSortLinks", script);
	}

	private string getReturnValue()
	{
		SummaryLinkFieldValue slv = getSummaryLinkValue();
		sortLinks(ref slv);
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SLWP_PARAM");
		stringBuilder.Append(";Action=SortLinks");
		stringBuilder.Append(";SummaryLinkValue=" + SPHttpUtility.UrlKeyValueEncode(slv.ToString()));
		return stringBuilder.ToString();
	}

	private void sortLinks(ref SummaryLinkFieldValue slv)
	{
		checked
		{
			try
			{
				string text = base.Request.Form["nodes"];
				if (string.IsNullOrEmpty(text) || !(text != "clean"))
				{
					return;
				}
				SimpleTree simpleTree = HierarchicalListBox.DeserializeNodes(base.Request.Form["nodes"]);
				string[] parents = simpleTree.GetParents();
				string[][][] children = simpleTree.GetChildren();
				bool flag = false;
				if (children.Length >= 1)
				{
					string[] array = children[0][0];
					SummaryLink summaryLink = slv.SummaryLinks[Convert.ToInt32(array[0], CultureInfo.InvariantCulture)];
					if (!summaryLink.IsGroupHeader)
					{
						flag = true;
					}
				}
				int num = 1;
				if (flag)
				{
					string[][] array2 = children[0];
					foreach (string[] array3 in array2)
					{
						SummaryLink summaryLink2 = slv.SummaryLinks[Convert.ToInt32(array3[0], CultureInfo.InvariantCulture)];
						summaryLink2.Group = string.Empty;
						summaryLink2.order = num;
						num++;
					}
				}
				else
				{
					int num2 = 0;
					string empty = string.Empty;
					for (int j = 0; j < children[0].Length; j++)
					{
						empty = children[0][j][0];
						SummaryLink summaryLink3 = slv.SummaryLinks[Convert.ToInt32(empty, CultureInfo.InvariantCulture)];
						summaryLink3.order = num++;
						if (parents.Length > num2 + 1 && string.CompareOrdinal(parents[num2 + 1], empty) == 0)
						{
							num2++;
							for (int k = 0; k < children[num2].Length; k++)
							{
								empty = children[num2][k][0];
								SummaryLink summaryLink4 = slv.SummaryLinks[Convert.ToInt32(empty, CultureInfo.InvariantCulture)];
								summaryLink4.order = num++;
							}
						}
					}
				}
				SummaryLinkOrderComparer comparer = new SummaryLinkOrderComparer();
				slv.SummaryLinks.Sort(comparer);
			}
			catch (FormatException ex)
			{
				ULS.SendTraceTag(943289464u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Unable to sort summary links: {0}", ex.Message);
				throw;
			}
		}
	}

	protected void InitializeNavigationEditSort(SummaryLinkFieldValue linkValue)
	{
		navigationChildren.RegisterType("Container", "container", "images/itdl.png", "images/itdl.png", childrenAllowed: true, parentRequired: false, canShowHide: false, canDelete: false);
		navigationChildren.RegisterType(NodeTypes.AuthoredLinkPlain.ToString(), Resources.GetString("NavigationTypePage"), "images/link.gif", "images/wp_doc.gif", childrenAllowed: false, parentRequired: true, canShowHide: false, canDelete: false);
		navigationChildren.RegisterType(NodeTypes.Heading.ToString(), Resources.GetString("NavigationTypeHeading"), "images/wp_doc.gif", "images/link.gif", childrenAllowed: true, parentRequired: false, canShowHide: false, canDelete: false);
		navigationChildren.AddNode(null, "Root", "RootTitle", "RootUrl", "RootDescription", "Container", "visible");
		linkValue.UpdateLinkProperties();
		bool flag = true;
		if (linkValue.SummaryLinks.Count > 0)
		{
			flag = !linkValue.SummaryLinks[0].IsGroupHeader;
		}
		checked
		{
			if (flag)
			{
				for (int i = 0; i < linkValue.SummaryLinks.Count; i++)
				{
					SummaryLink summaryLink = linkValue.SummaryLinks[i];
					addLinkToControl("Root", i.ToString(CultureInfo.InvariantCulture), summaryLink.Title, summaryLink.LinkUrl);
				}
				return;
			}
			string text = string.Empty;
			for (int j = 0; j < linkValue.SummaryLinks.Count; j++)
			{
				SummaryLink summaryLink2 = linkValue.SummaryLinks[j];
				if (summaryLink2.IsGroupHeader)
				{
					text = j.ToString(CultureInfo.InvariantCulture);
					addGroupHeaderToControl(text, summaryLink2.Title);
				}
				else
				{
					addLinkToControl(text, j.ToString(CultureInfo.InvariantCulture), summaryLink2.Title, summaryLink2.LinkUrl);
				}
			}
		}
	}

	private void addGroupHeaderToControl(string id, string groupName)
	{
		navigationChildren.AddNode("Root", id, groupName, "", "", NodeTypes.Heading.ToString(), "visible");
	}

	private void addLinkToControl(string parentId, string id, string linkName, string linkUrl)
	{
		navigationChildren.AddNode(parentId, id, linkName, linkUrl, "", NodeTypes.AuthoredLinkPlain.ToString(), "visible");
	}

	private SummaryLinkFieldValue getSummaryLinkValue()
	{
		string serializedValue = Page.Request.Form["SummaryLinkValue"];
		return new SummaryLinkFieldValue(serializedValue);
	}

	private void postbackSummaryLinkValueFromClient()
	{
		string script = "initializeHiddenFields();";
		SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpSortLinks), "initializeHiddenFieldsScript", script);
		PostBackOptions options = new PostBackOptions(this);
		string script2 = base.ClientScript.GetPostBackEventReference(options) + ";";
		SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpSortLinks), "postbackScript", script2);
	}
}
