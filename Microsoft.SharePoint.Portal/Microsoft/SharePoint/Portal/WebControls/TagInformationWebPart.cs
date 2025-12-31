using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:TagInformationWebPart")]
public sealed class TagInformationWebPart : WebPartLoc
{
	internal sealed class TagInformationControl : WebControl
	{
		private string displayLabel;

		private string description;

		private string[] rgFoundin;

		private string[] rgSynonymous;

		private Guid _termID;

		private List<Term> suggestion;

		internal TagInformationControl(Guid termid)
		{
			_termID = termid;
			InitializeTermData();
		}

		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		protected override void OnPreRender(EventArgs e)
		{
			CssRegistration.Register("Themable/portal.css");
			base.OnPreRender(e);
		}

		private static string GeneratePath(Term term)
		{
			string text = "[";
			if (term.TermSet != null)
			{
				text += term.TermSet.Name;
				text += ":";
			}
			text += term.GetPath();
			return text + "]";
		}

		private static string GeneratePathNoBrackets(Term term)
		{
			string text = string.Empty;
			if (term.TermSet != null)
			{
				text = term.TermSet.Name + ":";
			}
			return text + term.GetPath();
		}

		private void InitializeTermData()
		{
			int WorkingLCID;
			Term term = SocialTagUtility.GetTerm(_termID, out WorkingLCID);
			displayLabel = term.Name;
			description = term.GetDescription(WorkingLCID);
			if (term.Parent == null)
			{
				rgFoundin = new string[1] { (term.TermSet != null) ? term.TermSet.Name : term.Name };
			}
			else
			{
				rgFoundin = new string[1] { GeneratePathNoBrackets(term.Parent) };
			}
			LabelCollection labels = term.Labels;
			List<Microsoft.SharePoint.Taxonomy.Label> list = new List<Microsoft.SharePoint.Taxonomy.Label>();
			foreach (Microsoft.SharePoint.Taxonomy.Label item in labels)
			{
				if (!(item.Value == term.Name))
				{
					list.Add(item);
				}
			}
			if (list.Count > 0)
			{
				rgSynonymous = new string[list.Count];
				for (int i = 0; i < list.Count; i = checked(i + 1))
				{
					Microsoft.SharePoint.Taxonomy.Label label = list[i];
					rgSynonymous[i] = label.Value;
				}
			}
			TermCollection termsWithName = SocialTagUtility.GetTermsWithName(term.Name, WorkingLCID);
			suggestion = new List<Term>();
			foreach (Term item2 in termsWithName)
			{
				if (!(item2.Id == _termID))
				{
					suggestion.Add(item2);
				}
			}
		}

		private static void RenderItemLabel(HtmlTextWriter writer, string label)
		{
			writer.Write("<div class=\"ms-socialTagInformationLabel\">");
			writer.Write(SPHttpUtility.HtmlEncode(label));
			writer.Write("</div>");
		}

		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		protected override void Render(HtmlTextWriter writer)
		{
			writer.Write("<div style=\"ms-wpBody\">");
			string text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagInformationWebPart_About_TextFormat));
			string text2 = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagInformationWebPart_About_TextPrefix));
			string text3 = string.Format(CultureInfo.InvariantCulture, "<span>{0}</span>", new object[1] { displayLabel });
			string value = string.Format(CultureInfo.InvariantCulture, "<span class='ms-socialTagInfoTitle'>" + text + "</span>", new object[2] { text2, text3 });
			writer.Write("<div class=\"ms-sectionheader\">");
			writer.Write("<img src=\"" + SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(ResourceFilePath.SharedImageUrl("SocialTag.png"))) + "\" />");
			writer.Write("<span style=\"padding-left:5px\">");
			writer.Write(value);
			writer.Write("</span>");
			writer.Write("</div>");
			writer.Write("<div class='ms-socialTagInfoRelatedInfo'>");
			if (!string.IsNullOrEmpty(description))
			{
				writer.Write("<div class=\"ms-socialTagInformationDescription\">");
				writer.Write("<span>");
				writer.Write(SPHttpUtility.HtmlEncode(description));
				writer.Write("</span>");
				writer.Write("</div>");
			}
			if (suggestion != null && suggestion.Count > 0)
			{
				Uri tagProfileUrl = SocialDataGlobal.GetTagProfileUrl(SPServiceContext.Current);
				value = StringResourceManager.GetString(LocStringId.TagInformationWebPart_SimillarResult_Text);
				RenderItemLabel(writer, value);
				foreach (Term item in suggestion)
				{
					if (!(item.Id == Guid.Empty))
					{
						string urlAttributeToEncode = tagProfileUrl.AbsoluteUri + "?" + SPHttpUtility.UrlKeyValueEncode("termid", item.Id.ToString());
						string value2 = string.Format(CultureInfo.InvariantCulture, "<img style=\"vertical-align:middle\" alt=\"{0}\" title=\"{0}\" src=\"{1}\" />", new object[2]
						{
							HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.SocialControl_ImageAlt_Tag)),
							SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(ResourceFilePath.SharedImageUrl("EMMTerm.png")))
						});
						writer.Write("<div>");
						writer.Write(value2);
						if (!string.IsNullOrEmpty(item.GetPath()))
						{
							writer.Write("<a style=\"padding-left:5px\" href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode) + "\">");
							writer.Write(SPHttpUtility.HtmlEncode(GeneratePath(item)));
							writer.Write("</a>");
						}
						writer.Write("</div>");
					}
				}
			}
			if (rgFoundin != null && rgFoundin.Length > 0)
			{
				value = StringResourceManager.GetString(LocStringId.TagInformationWebPart_FoundIn_Text);
				RenderItemLabel(writer, value);
				string value3 = string.Format(CultureInfo.InvariantCulture, "<img style=\"vertical-align:middle\" alt=\"{0}\" title=\"{0}\" src=\"{1}\" />", new object[2]
				{
					HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.SocialControl_ImageAlt_TermSet)),
					SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(ResourceFilePath.SharedImageUrl("EMMGroup.png")))
				});
				string[] array = rgFoundin;
				foreach (string valueToEncode in array)
				{
					writer.Write("<div>");
					writer.Write(value3);
					writer.Write("<span style=\"padding-left:5px\">");
					writer.Write(SPHttpUtility.HtmlEncode(valueToEncode));
					writer.Write("</span>");
					writer.Write("</div>");
				}
			}
			if (rgSynonymous != null && rgSynonymous.Length > 0)
			{
				value = StringResourceManager.GetString(LocStringId.TagInformationWebPart_Synonymous_Text);
				RenderItemLabel(writer, value);
				string value4 = string.Format(CultureInfo.InvariantCulture, "<img style=\"vertical-align:middle\" alt=\"{0}\" title=\"{0}\" src=\"{1}\" />", new object[2]
				{
					HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.SocialControl_ImageAlt_Tag)),
					SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(ResourceFilePath.SharedImageUrl("EMMCopyTerm.png")))
				});
				string[] array2 = rgSynonymous;
				foreach (string valueToEncode2 in array2)
				{
					writer.Write("<div>");
					writer.Write(value4);
					writer.Write("<span style=\"padding-left:5px\">");
					writer.Write(SPHttpUtility.HtmlEncode(valueToEncode2));
					writer.Write("</span>");
					writer.Write("</div>");
				}
			}
			writer.Write("</div>");
			writer.Write("</div>");
		}
	}

	private Guid _termID;

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[1]
		{
			new WebPartToolPart()
		};
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!(Page is TagProfileWebPartPage))
		{
			Enabled = false;
			return;
		}
		try
		{
			_termID = new Guid(Page.Request[SocialTagUtility.TermIDQueryString]);
		}
		catch (ArgumentNullException)
		{
			Visible = false;
		}
		catch (FormatException)
		{
			Visible = false;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register("SocialData.css");
		CssClass = "ms-socialTagInfoPanel";
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (!Enabled)
		{
			Controls.Add(new LiteralControl(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagProfilePage_WebPartNotAvailable))));
			return;
		}
		TagInformationControl child = new TagInformationControl(_termID);
		Controls.Add(child);
	}

	public TagInformationWebPart()
	{
	}
}
