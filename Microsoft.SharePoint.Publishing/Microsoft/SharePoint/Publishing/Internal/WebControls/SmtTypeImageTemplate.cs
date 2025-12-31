using System;
using System.ComponentModel;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[ToolboxData("<{0}:SmtTypeImageTemplate runat=server></{0}:SmtTypeImageTemplate>")]
internal sealed class SmtTypeImageTemplate : ITemplate
{
	void ITemplate.InstantiateIn(Control container)
	{
		Image image = new Image();
		image.DataBinding += Img_BindData;
		container.Controls.Add(image);
	}

	private void Img_BindData(object sender, EventArgs e)
	{
		Image image = (Image)sender;
		image.ImageAlign = ImageAlign.Middle;
		GridViewRow gridViewRow = (GridViewRow)image.NamingContainer;
		ICustomTypeDescriptor customTypeDescriptor = (ICustomTypeDescriptor)gridViewRow.DataItem;
		int num = 0;
		while (customTypeDescriptor != null && num < customTypeDescriptor.GetProperties().Count)
		{
			PropertyDescriptor propertyDescriptor = customTypeDescriptor.GetProperties()[num];
			if (propertyDescriptor.DisplayName.Equals("TypeImage") || propertyDescriptor.Name.Equals("TypeImage") || propertyDescriptor.Name.Equals("DocIcon") || propertyDescriptor.DisplayName.Equals("DocIcon"))
			{
				string text = propertyDescriptor.GetValue(gridViewRow.DataItem) as string;
				SmtImageLinkProvider smtImageLinkProvider = new SmtImageLinkProvider(text);
				image.ImageUrl = smtImageLinkProvider.ImageUrl;
				image.AlternateText = smtImageLinkProvider.ImageAltText;
				if (!ObjectSerializer.IsValidContext(text))
				{
					break;
				}
				ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(text);
				StringBuilder stringBuilder = new StringBuilder("['");
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder.Append(Resources.GetFormattedString("SmtTooltipType", smtImageLinkProvider.ImageAltText.Replace("'", "\\'")));
				stringBuilder2.Append(Resources.GetFormattedString("SmtTooltipType", smtImageLinkProvider.ImageAltText));
				if (objectSerializer.Type == "SPListItem" || objectSerializer.Type == "SPFile")
				{
					if (objectSerializer.AllowsVersioning)
					{
						stringBuilder.Append("','");
						stringBuilder.Append(Resources.GetFormattedString("SmtTooltipVersion", objectSerializer.VersionLabel));
						stringBuilder2.Append(Resources.GetFormattedString("SmtTooltipVersion", objectSerializer.VersionLabel));
					}
					if (objectSerializer.IsCheckedOut)
					{
						stringBuilder.Append("','");
						stringBuilder.Append(Resources.GetFormattedString("SmtTooltipCheckedOutBy", CommonUtilities.GetCheckoutUserName(objectSerializer.File)).Replace("\\", "\\\\"));
						stringBuilder2.Append(Resources.GetFormattedString("SmtTooltipCheckedOutBy", CommonUtilities.GetCheckoutUserName(objectSerializer.File)).Replace("\\", "\\\\"));
					}
				}
				stringBuilder.Append("']");
				image.Attributes.Add("onmouseover", "javascript: SmtDisplayPopup(event," + stringBuilder.ToString() + ");");
				image.Attributes.Add("onmouseout", "javascript: SmtClearPopUp();");
				image.Attributes.Add("title", "");
				image.AlternateText = stringBuilder2.ToString();
				break;
			}
			num = checked(num + 1);
		}
	}
}
