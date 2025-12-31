using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Displays informative messages about Web Part connections to filter consumers.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FilterConsumerInfoBar : FilterInfoBar
{
	private Collection<Type> consumerTypes;

	private bool showStatusInViewMode;

	/// <summary>Gets a collection of Web Part–to–Web Part connection interface types to which this filter consumer can connect.</summary>
	public Collection<Type> ConsumerFilterTypes => consumerTypes;

	/// <summary>Gets or sets a Boolean value that indicates whether the connection status should be shown or hidden when the page is in View mode.</summary>
	public bool ShowStatusInViewMode
	{
		get
		{
			return showStatusInViewMode;
		}
		set
		{
			showStatusInViewMode = value;
		}
	}

	/// <summary>Gets a reference to the parent Web Part of the current <see cref="T:Microsoft.SharePoint.WebPartPages.FilterConsumerInfoBar" />.</summary>
	protected System.Web.UI.WebControls.WebParts.WebPart FilterConsumer
	{
		get
		{
			Control parent = Parent;
			System.Web.UI.WebControls.WebParts.WebPart webPart = null;
			while (parent != null && !(parent is System.Web.UI.WebControls.WebParts.WebPart))
			{
				parent = parent.Parent;
			}
			webPart = parent as System.Web.UI.WebControls.WebParts.WebPart;
			if (webPart == null)
			{
				ULS.SendTraceTag(943287399u, ULSCat.msoulscat_WSS_WebParts, ULSTraceLevel.Medium, "FilterConsumerInfoBar is was not parented or parented under a non-WebPart control");
			}
			return webPart;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.FilterConsumerInfoBar" /> class.</summary>
	public FilterConsumerInfoBar()
	{
		consumerTypes = new Collection<Type>();
		consumerTypes.Add(typeof(ITransformableFilterValues));
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		System.Web.UI.WebControls.WebParts.WebPart filterConsumer = FilterConsumer;
		if (filterConsumer == null || base.WebPartManager == null || !base.WebPartManager.DisplayMode.AllowPageDesign)
		{
			return;
		}
		Collection<string> collection = new Collection<string>();
		Collection<string> collection2 = new Collection<string>();
		foreach (SPWebPartConnection sPWebPartConnection in base.WebPartManager.SPWebPartConnections)
		{
			if (!sPWebPartConnection.IsActive)
			{
				continue;
			}
			Type interfaceType = sPWebPartConnection.ProviderConnectionPoint.InterfaceType;
			if (sPWebPartConnection.Consumer != filterConsumer)
			{
				continue;
			}
			bool flag = false;
			bool flag2 = false;
			_ = string.Empty;
			foreach (Type consumerType in consumerTypes)
			{
				if (interfaceType.Equals(consumerType) || interfaceType.IsSubclassOf(consumerType))
				{
					flag = true;
					IFilterValues filterValues = sPWebPartConnection.ProviderConnectionPoint.GetObject(sPWebPartConnection.Provider) as IFilterValues;
					if (filterValues == null)
					{
						filterValues = sPWebPartConnection.Transformer as IFilterValues;
					}
					if (filterValues != null && filterValues.ParameterValues != null && filterValues.ParameterValues.Count > 0)
					{
						flag2 = true;
					}
					break;
				}
			}
			if (flag && (showStatusInViewMode || base.WebPartManager.DisplayMode != System.Web.UI.WebControls.WebParts.WebPartManager.BrowseDisplayMode))
			{
				collection.Add(sPWebPartConnection.Provider.Title);
			}
			if (flag2)
			{
				collection2.Add(sPWebPartConnection.Provider.Title);
			}
		}
		string messageFormat = WebPartPageResource.GetString("FilteredByFormat", CultureInfo.CurrentCulture);
		string messageFormat2 = WebPartPageResource.GetString("ActiveFiltersFormat", CultureInfo.CurrentCulture);
		string multiProvidersFormat = WebPartPageResource.GetString("FilteredByDelimiterFormat", CultureInfo.CurrentCulture);
		AddProvidersMessage(messageFormat, multiProvidersFormat, collection, showFilterIcon: false);
		AddProvidersMessage(messageFormat2, multiProvidersFormat, collection2, showFilterIcon: true);
	}

	private void AddProvidersMessage(string messageFormat, string multiProvidersFormat, Collection<string> providers, bool showFilterIcon)
	{
		if (providers.Count <= 0)
		{
			return;
		}
		bool flag = true;
		string text = string.Empty;
		foreach (string provider in providers)
		{
			if (flag)
			{
				text = provider;
				flag = false;
			}
			else
			{
				text = string.Format(CultureInfo.CurrentCulture, multiProvidersFormat, new object[2] { text, provider });
			}
		}
		AddMessage(string.Format(CultureInfo.CurrentCulture, messageFormat, new object[1] { text }), showFilterIcon);
	}
}
