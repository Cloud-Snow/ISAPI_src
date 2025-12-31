using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Represents a field (column) in a list of images that contains the dimensions of an image. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileImageSizeSpecificField : SPMobileComputedField
{
	/// <summary>Gets the maximum number of characters that can be used to express the image size. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the largest possible size of any value in the field (column).</returns>
	public override int TextLengthLimit
	{
		get
		{
			string key = TextLengthLimitKey;
			if (IsView)
			{
				key = TextLengthLimitKeyForView;
			}
			return SPMobileUtility.GetMobileConfigValueAsInt(Web, key);
		}
	}

	protected override bool IsEllipsisRenderingText => true;

	protected override MobileControl CreateControlForView()
	{
		string fieldName = "ImageWidth";
		string fieldName2 = "ImageHeight";
		bool flag = SPMobileUtility.IsValidField(Item, fieldName);
		bool flag2 = SPMobileUtility.IsValidField(Item, fieldName2);
		if (flag && flag2)
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string text = Convert.ToString(Item[fieldName], invariantCulture);
			string text2 = Convert.ToString(Item[fieldName2], invariantCulture);
			if (!text.Equals("0"))
			{
				string text3 = SPResource.GetString("MobileImageSize", text, text2);
				int textLengthLimit = TextLengthLimit;
				if (NeedEllipsisRendering)
				{
					text3 = SPMobileUtility.GetEllipsisString(text3, textLengthLimit);
				}
				LabelControl.Text = text3;
			}
		}
		return LabelControl;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileImageSizeSpecificField" /> class. </summary>
	public SPMobileImageSizeSpecificField()
	{
	}
}
