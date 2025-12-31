using System;
using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Defines the HtmlDesigner attribute that is used on a Web Part custom property. It specifies if a custom property uses a custom builder and the URL of the builder, or if the custom property does not use any builder, including any default builder.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AttributeUsage(AttributeTargets.Property)]
public sealed class HtmlDesignerAttribute : Attribute
{
	private string _builderUrl = string.Empty;

	private string _builderType = string.Empty;

	private string _builderArguments = string.Empty;

	private string _dialogArguments = "dialogHeight:570px;dialogWidth:430px;help:no;status:no;resizable:yes";

	/// <summary>Gets the URL of the property builder Web page. </summary>
	/// <returns>String URL of the property builder Web page.</returns>
	public string BuilderUrl => _builderUrl;

	/// <summary>Gets or sets the type of custom HTML property builder. </summary>
	/// <returns>String Specifies the type of builder. Use the <see cref="T:Microsoft.SharePoint.WebPartPages.DesignerBuilderType" /> to support builders of these types: color, date, file, font, picture, and string. </returns>
	public string HtmlEditorBuilderType
	{
		get
		{
			return _builderType;
		}
		set
		{
			if (value != null)
			{
				_builderType = value;
			}
		}
	}

	/// <summary>Gets or sets the arguments, if any, to be passed to the custom HTML property builder. </summary>
	/// <returns>String Containing the arguments that are passed to the custom builder.</returns>
	public string BuilderArguments
	{
		get
		{
			return _builderArguments;
		}
		set
		{
			if (value != null)
			{
				_builderArguments = value;
			}
		}
	}

	/// <summary>Gets or sets the shape, size, or other features of the custom properties builder dialog box. </summary>
	/// <returns>String Specifies the properties for the custom properties builder dialog box.The following list details the allowable values for the DialogFeatures property:OptionValuesDescriptiondialogHeightsHeightSets the height of the dialog box.dialogLeftsXPosSets the left position of the dialog box relative to the upper-left corner of the desktop.dialogTopsYPosSets the top position of the dialog box relative to the upper-left corner of the desktop.dialogWidthsWidthSets the width of the dialog box.centeryes, no, 1, 0, on, offSpecifies whether to center the dialog box within the desktop. The default is Yes. dialogHideyes, no, 1, 0, on, offSpecifies whether the dialog box is hidden when printing or using print preview. This feature is only available when a dialog box is opened from a trusted application. The default is No.edgesunken, raisedSpecifies the edge style of the dialog box. The default is Raised.helpyes, no, 1, 0, on, offSpecifies whether the dialog box displays the context-sensitive Help icon. The default is Yes. resizableyes, no, 1, 0, on, offSpecifies whether the dialog box has fixed dimensions. The default is No. scrollyes, no, 1, 0, on, offSpecifies whether the dialog box displays scrollbars. The default is Yes. statusyes, no, 1, 0, on, offSpecifies whether the dialog box displays a status bar. The default is Yes for untrusted dialog boxes and No for trusted dialog boxes. unadornedyes, no, 1, 0, on, offSpecifies whether the dialog box displays the window border. This feature is only available when a dialog box is opened from a trusted application. The default is No. </returns>
	public string DialogFeatures
	{
		get
		{
			return _dialogArguments;
		}
		set
		{
			if (value != null)
			{
				_dialogArguments = value;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.HtmlDesignerAttribute" /> class.</summary>
	/// <param name="url"></param>
	public HtmlDesignerAttribute(string url)
	{
		if (url != null)
		{
			_builderUrl = url;
		}
	}
}
