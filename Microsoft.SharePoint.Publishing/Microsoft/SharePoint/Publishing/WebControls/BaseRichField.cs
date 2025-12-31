using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code..</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseRichField : RichTextField
{
	private string mylclDefaultAssetLocation = "";

	private HtmlValidationContext validationContext = new HtmlValidationContext();

	public override string V4RTEClientId => null;

	/// <summary>Gets or sets the server-relative URL string to the default location in SharePoint Server from which to add links to this control.</summary>
	/// <returns>Server-relative URL string to the default location in SharePoint Server from which to add links to this control. Default value is an empty string.</returns>
	[Browsable(true)]
	public string DefaultAssetLocation
	{
		get
		{
			return mylclDefaultAssetLocation;
		}
		set
		{
			mylclDefaultAssetLocation = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected abstract Type ExpectedSPFieldClassType { get; }

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected abstract Type ExpectedEditControlClassType { get; }

	internal virtual string AriaLabel => Field.Title;

	internal string tracingIdentifier => "[" + GetType().Name + " \"" + base.FieldName + "\"]";

	internal HtmlValidationContext ValidationContext => validationContext;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected BaseRichField()
	{
		base.HandleTextField = false;
		base.HideWikiLabel = true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="editControl"></param>
	protected abstract void PopulateEditControlFields(object editControl);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (!base.IsFieldValueCached)
		{
			if (Field == null)
			{
				Visible = false;
				return;
			}
			if (!Field.GetType().Equals(ExpectedSPFieldClassType))
			{
				ULS.SendTraceTag(926248761u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "{0} The SPField for FieldName[{1}] was of ClassType[{2}].  ExpectedType[{3}].", tracingIdentifier, base.FieldName, Field.GetType().FullName, ExpectedSPFieldClassType.FullName);
				Visible = false;
				return;
			}
		}
		base.CreateChildControls();
		if (base.ControlMode != SPControlMode.Display)
		{
			Control control = TemplateContainer.FindControl(base.TemplateName);
			if (control == null || !control.GetType().Equals(ExpectedEditControlClassType))
			{
				throwExceptionEditControlMissing();
			}
			PopulateEditControlFields(control);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="output"></param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		EnsureChildControls();
		output.Write("<div id=\"" + ClientID + "_label\" style='display:none'>");
		if (Field != null)
		{
			output.Write(SPHttpUtility.HtmlEncode(AriaLabel));
		}
		else
		{
			output.Write(SPHttpUtility.HtmlEncode(SPResource.GetString("RTELabel")));
		}
		output.Write("</div>");
		output.Write("<div id=\"" + ClientID + "__ControlWrapper_" + GetType().Name + "\" class=\"ms-rtestate-field\" style=\"display:inline\" aria-labelledby=\"" + ClientID + "_label\">");
		base.Render(output);
		output.Write("</div>");
	}

	internal void throwExceptionEditControlMissing()
	{
		string format = Resources.GetString("FieldControlsErrorCouldNotFindEditControl");
		ArgumentException ex = new ArgumentException(string.Format(CultureInfo.CurrentUICulture, format, new object[2] { tracingIdentifier, base.TemplateName }));
		ULS.SendTraceTag(926248801u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "{0} Corrupted control template. Please check RenderingTemplate of {1} in the control template ascx file.", tracingIdentifier, base.TemplateName);
		throw ex;
	}

	internal static Guid DefaultValidSiteId(SPSite site)
	{
		return site.ID;
	}
}
