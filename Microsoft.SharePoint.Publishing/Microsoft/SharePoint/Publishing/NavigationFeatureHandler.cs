using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides event handlers that are called when Navigation or NavigationProperties features are activated, deactivated, installed, or uninstalled.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class NavigationFeatureHandler : SPFeatureReceiver
{
	/// <summary>Handles the event raised when a Navigation or NavigationProperties feature is activated.</summary>
	/// <param name="receiverProperties">Properties of a feature activation event.</param>
	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		CommonUtilities.ConfirmNotNull(receiverProperties.Definition, "receiverProperties.Definition");
		if (receiverProperties.Definition.Scope == SPFeatureScope.Site)
		{
			SPSite sPSite = (SPSite)receiverProperties.Feature.Parent;
			if (sPSite == null)
			{
				return;
			}
			if (sPSite.CompatibilityLevel >= 15)
			{
				CommonUtilities.ActivateFeature(sPSite.Features, Microsoft.SharePoint.Taxonomy.FeatureIds.Taxonomy, "OSRV");
			}
		}
		else
		{
			if (receiverProperties.Definition.Scope != SPFeatureScope.Web)
			{
				ULS.SendTraceTag(909259627u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Feature definition scope was unexpected for navigation: {0}", receiverProperties.Definition.Scope.ToString());
				return;
			}
			SPWeb sPWeb = (SPWeb)receiverProperties.Feature.Parent;
			if (sPWeb == null)
			{
				return;
			}
			ApplyNavigationProperties(PublishingWeb.GetPublishingWeb(sPWeb), receiverProperties.Feature.Properties);
		}
		ULS.SendTraceTag(909259628u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Portal navigation feature activation event handled successfully.");
	}

	private static void ApplyNavigationProperties(PublishingWeb publishingWeb, SPFeaturePropertyCollection properties)
	{
		if (publishingWeb.Web.AllProperties.ContainsKey("NavigationPropertiesSet"))
		{
			return;
		}
		CmsSecurityUtilities.RunWithWebCulture(publishingWeb.Web, delegate
		{
			CommonUtilities.ConfirmNotCentralAdminWebApp(publishingWeb.Web);
			for (int i = 0; i < properties.Count; i = checked(i + 1))
			{
				SPFeatureProperty sPFeatureProperty = properties[i] as SPFeatureProperty;
				switch (sPFeatureProperty.Name)
				{
				case "InheritGlobalNavigation":
					publishingWeb.Navigation.InheritGlobal = bool.Parse(sPFeatureProperty.Value);
					break;
				case "InheritCurrentNavigation":
					publishingWeb.Navigation.InheritCurrent = bool.Parse(sPFeatureProperty.Value);
					break;
				case "ShowSiblings":
					publishingWeb.Navigation.ShowSiblings = bool.Parse(sPFeatureProperty.Value);
					break;
				case "IncludeSubSites":
				{
					bool flag2 = bool.Parse(sPFeatureProperty.Value);
					publishingWeb.Navigation.GlobalIncludeSubSites = flag2;
					publishingWeb.Navigation.CurrentIncludeSubSites = flag2;
					break;
				}
				case "IncludePages":
				{
					bool flag = bool.Parse(sPFeatureProperty.Value);
					publishingWeb.Navigation.GlobalIncludePages = flag;
					publishingWeb.Navigation.CurrentIncludePages = flag;
					break;
				}
				case "GlobalIncludeSubSites":
					publishingWeb.Navigation.GlobalIncludeSubSites = bool.Parse(sPFeatureProperty.Value);
					break;
				case "GlobalIncludePages":
					publishingWeb.Navigation.GlobalIncludePages = bool.Parse(sPFeatureProperty.Value);
					break;
				case "CurrentIncludeSubSites":
					publishingWeb.Navigation.CurrentIncludeSubSites = bool.Parse(sPFeatureProperty.Value);
					break;
				case "CurrentIncludePages":
					publishingWeb.Navigation.CurrentIncludePages = bool.Parse(sPFeatureProperty.Value);
					break;
				case "GlobalDynamicChildLimit":
					publishingWeb.Navigation.GlobalDynamicChildLimit = int.Parse(sPFeatureProperty.Value);
					break;
				case "CurrentDynamicChildLimit":
					publishingWeb.Navigation.CurrentDynamicChildLimit = int.Parse(sPFeatureProperty.Value);
					break;
				case "OrderingMethod":
					publishingWeb.Navigation.OrderingMethod = (OrderingMethod)Enum.Parse(typeof(OrderingMethod), sPFeatureProperty.Value);
					break;
				case "AutomaticSortingMathod":
				case "AutomaticSortingMethod":
					publishingWeb.Navigation.AutomaticSortingMethod = (AutomaticSortingMethod)Enum.Parse(typeof(AutomaticSortingMethod), sPFeatureProperty.Value);
					break;
				case "SortAscending":
					publishingWeb.Navigation.SortAscending = bool.Parse(sPFeatureProperty.Value);
					break;
				case "IncludeInGlobalNavigation":
					publishingWeb.IncludeInGlobalNavigation = bool.Parse(sPFeatureProperty.Value);
					break;
				case "IncludeInCurrentNavigation":
					publishingWeb.IncludeInCurrentNavigation = bool.Parse(sPFeatureProperty.Value);
					break;
				}
			}
			publishingWeb.SetBooleanProperty("NavigationPropertiesSet", newValue: true);
			publishingWeb.Update();
			if (publishingWeb.Web.Site.CompatibilityLevel >= 15)
			{
				FriendlyUrlUtilities.ActivateManagedNavigation(publishingWeb.Web);
			}
		});
	}

	/// <summary>Handles the event raised when a Navigation or NavigationProperties feature is deactivated.</summary>
	/// <param name="receiverProperties">Properties of a feature deactivation event.</param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		CommonUtilities.ConfirmNotNull(receiverProperties.Definition, "receiverProperties.Definition");
		if (receiverProperties.Definition.Scope == SPFeatureScope.Web)
		{
			SPWeb sPWeb = (SPWeb)receiverProperties.Feature.Parent;
			if (sPWeb != null && sPWeb.AllProperties.ContainsKey("NavigationProperiesSet"))
			{
				sPWeb.AllProperties.Remove("NavigationPropertiesSet");
			}
		}
	}

	/// <summary>Handles the event raised when a Navigation or NavigationProperties feature is installed.</summary>
	/// <param name="properties">Properties of a feature installation event.</param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Handles the event raised when a Navigation or NavigationProperties feature is uninstalled.</summary>
	/// <param name="properties">Properties of a feature uninstall event.</param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.SharePoint.Publishing.NavigationFeatureHandler" /> object.</summary>
	public NavigationFeatureHandler()
	{
	}
}
