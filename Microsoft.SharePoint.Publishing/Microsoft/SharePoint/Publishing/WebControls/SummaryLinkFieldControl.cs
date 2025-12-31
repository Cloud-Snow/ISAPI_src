using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Web control that is associated with a SummaryLinkField.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SummaryLinkFieldControl : BaseFieldControl
{
	private ContentDirection direction;

	private PartChromeType chromeType = PartChromeType.None;

	private string title = "";

	private string description = "";

	private string mainXslLink = "";

	private string headerXslLink = "";

	private string itemXslLink = "";

	private SummaryLinkWebPart wrappedControl;

	/// <summary>Gets or sets the field value of the SummaryLink data.</summary>
	/// <returns>The SummaryLinkFieldValue that is associated with the control.</returns>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			return wrappedControl.SummaryLinkValue;
		}
		set
		{
			EnsureChildControls();
			wrappedControl.SummaryLinkValue = (value as SummaryLinkFieldValue) ?? new SummaryLinkFieldValue(value as string);
		}
	}

	/// <summary>Specifies a language direction for text and the frame.</summary>
	public ContentDirection Direction
	{
		get
		{
			return direction;
		}
		set
		{
			direction = value;
		}
	}

	/// <summary>Specifies the type of border that frames the control.</summary>
	public PartChromeType ChromeType
	{
		get
		{
			return chromeType;
		}
		set
		{
			chromeType = value;
		}
	}

	/// <summary>Specifies the title for the control.</summary>
	public string Title
	{
		get
		{
			return title;
		}
		set
		{
			title = value;
		}
	}

	/// <summary>Specifies the description for the control.</summary>
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	/// <summary>Link to the main style sheet used to render the contents of the SummaryLinkFieldControl.</summary>
	public string MainXslLink
	{
		get
		{
			return mainXslLink;
		}
		set
		{
			mainXslLink = value;
		}
	}

	/// <summary>Link to the header XSL style sheet used to render SummaryLink Group Headers.</summary>
	public string HeaderXslLink
	{
		get
		{
			return headerXslLink;
		}
		set
		{
			headerXslLink = value;
		}
	}

	/// <summary>Link to the Item style sheet used to render individual SummaryLinks.</summary>
	public string ItemXslLink
	{
		get
		{
			return itemXslLink;
		}
		set
		{
			itemXslLink = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		SummaryLinkWebPart summaryLinkWebPart = new SummaryLinkWebPart(this);
		wrappedControl = summaryLinkWebPart;
		wrappedControl.ID = ID;
		wrappedControl.Direction = direction;
		wrappedControl.ChromeType = chromeType;
		wrappedControl.Title = title;
		wrappedControl.Description = description;
		wrappedControl.MainXslLink = mainXslLink;
		wrappedControl.ItemXslLink = itemXslLink;
		wrappedControl.HeaderXslLink = headerXslLink;
		wrappedControl.SuppressWebPartChrome = true;
		wrappedControl.Width = "100%";
		SummaryLinkFieldValue summaryLinkFieldValue = null;
		PublishingPage publishingPage = PublishingPage.TryGetPublishingPage(SPContext.Current.ListItem);
		if (publishingPage != null)
		{
			SPField field = Field;
			if (field == null)
			{
				ULS.SendTraceTag(7440199u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SummaryLinkFieldControl Field property is null. Field name: {0}", base.FieldName);
			}
			else
			{
				object obj = publishingPage.ListItem[field.InternalName];
				summaryLinkFieldValue = ((!(obj is string serializedValue)) ? (obj as SummaryLinkFieldValue) : new SummaryLinkFieldValue(serializedValue));
				if (summaryLinkFieldValue == null && obj != null)
				{
					ULS.SendTraceTag(7440200u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Element is not one of the expected types SummaryLinkFieldValue or string. Type is: {0}", obj.GetType().ToString());
				}
			}
		}
		if (summaryLinkFieldValue == null)
		{
			summaryLinkFieldValue = new SummaryLinkFieldValue();
		}
		wrappedControl.SummaryLinkValue = summaryLinkFieldValue;
		if (!base.IsFieldValueCached)
		{
			Controls.Add(wrappedControl);
		}
	}

	/// <param name="output"></param>
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		output.Write("<div id=\"" + SPHttpUtility.HtmlEncode(ClientID) + "__ControlWrapper_" + SPHttpUtility.HtmlEncode(GetType().Name) + "\" style=\"display:inline\">");
		RenderChildren(output);
		output.Write("</div>");
	}

	/// <param name="output"></param>
	protected override void RenderFieldForInput(HtmlTextWriter output)
	{
		output.Write("<div id=\"" + SPHttpUtility.HtmlEncode(ClientID) + "__ControlWrapper_" + SPHttpUtility.HtmlEncode(GetType().Name) + "\" width=\"100%\">");
		RenderChildren(output);
		output.Write("</div>");
	}

	/// <summary>Initializes a new instance of the SummaryLinkFieldControl object.</summary>
	public SummaryLinkFieldControl()
	{
	}
}
