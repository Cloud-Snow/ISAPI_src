using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a InputFormCheckBoxList.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InputFormCheckBoxList : CheckBoxList
{
	private sealed class SPCheckBoxListHtmlTextWriter : HtmlTextWriter
	{
		public SPCheckBoxListHtmlTextWriter(HtmlTextWriter baseWriter)
			: base(baseWriter)
		{
		}

		protected override bool OnTagRender(string name, HtmlTextWriterTag key)
		{
			bool result = true;
			switch (key)
			{
			case HtmlTextWriterTag.Input:
				AddStyleAttribute(HtmlTextWriterStyle.PaddingLeft, "5px");
				break;
			case HtmlTextWriterTag.Label:
				WriteEndTag(GetTagName(HtmlTextWriterTag.Td));
				WriteFullBeginTag(GetTagName(HtmlTextWriterTag.Td));
				break;
			case HtmlTextWriterTag.Td:
				AddAttribute(HtmlTextWriterAttribute.Valign, "top");
				break;
			default:
				result = base.OnTagRender(name, key);
				break;
			}
			return result;
		}
	}

	/// <param name="baseWriter"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter baseWriter)
	{
		base.Render((HtmlTextWriter)new SPCheckBoxListHtmlTextWriter(baseWriter));
	}

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.SharePoint.WebControls.InputFormCheckBoxList" /> class.</summary>
	public InputFormCheckBoxList()
	{
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		RepeatDirection = RepeatDirection.Vertical;
		RepeatLayout = RepeatLayout.Table;
	}
}
