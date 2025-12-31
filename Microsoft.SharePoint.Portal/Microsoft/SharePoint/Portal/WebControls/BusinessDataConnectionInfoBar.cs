using System;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class BusinessDataConnectionInfoBar : FilterInfoBar
{
	protected override void OnPreRender(EventArgs e)
	{
		if (Parent == null)
		{
			throw new InvalidOperationException("WebPartConnectionsInfoBar must be child of a Control");
		}
		if (base.WebPartManager == null || base.WebPartManager.DisplayMode == System.Web.UI.WebControls.WebParts.WebPartManager.BrowseDisplayMode)
		{
			return;
		}
		Control parent = Parent;
		foreach (WebPartConnection connection in base.WebPartManager.Connections)
		{
			if (connection.Consumer != null && connection.Provider != null)
			{
				if (connection.Provider.Equals(parent))
				{
					string message = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataWebPart_ProvidingConnectionValues_Text), new object[2]
					{
						connection.ProviderConnectionPoint.DisplayName,
						connection.Consumer.DisplayTitle
					});
					AddMessage(message);
				}
				if (connection.Consumer.Equals(parent))
				{
					string message2 = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataWebPart_ConsumingConnectionValues_Text), new object[2]
					{
						connection.ConsumerConnectionPoint.DisplayName,
						connection.Provider.DisplayTitle
					});
					AddMessage(message2);
				}
			}
		}
	}

	protected override void RenderContents(HtmlTextWriter writer)
	{
		writer.AddStyleAttribute(HtmlTextWriterStyle.PaddingLeft, "5px");
		base.RenderContents(writer);
	}
}
