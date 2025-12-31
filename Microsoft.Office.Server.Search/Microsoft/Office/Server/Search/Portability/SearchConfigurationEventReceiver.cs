using System;
using System.IO;
using System.IO.Compression;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Portability;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SearchConfigurationEventReceiver : SPItemEventReceiver
{
	private enum ListEventType
	{
		ItemAdd,
		ItemUpdate
	}

	public override void ItemAdded(SPItemEventProperties properties)
	{
		base.ItemAdded(properties);
		ImportSearchSettings(properties, ListEventType.ItemAdd);
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		base.ItemUpdated(properties);
		ImportSearchSettings(properties, ListEventType.ItemUpdate);
	}

	private void ImportSearchSettings(SPItemEventProperties properties, ListEventType listEventType)
	{
		if (properties == null || properties.List == null)
		{
			return;
		}
		SPListItem sPListItem = null;
		sPListItem = properties.ListItem;
		if (properties.Web.Site.WebApplication.UseClaimsAuthentication)
		{
			try
			{
				using (new SPServiceContextScope(SPServiceContext.GetContext(properties.Site)))
				{
					SPIdentityContext sPIdentityContext = SPIdentityContext.Create(properties.Site.UserToken);
					using (sPIdentityContext.Impersonate())
					{
						ImportSettings(properties, listEventType, sPListItem);
						return;
					}
				}
			}
			catch (Exception ex)
			{
				bool eventFiringEnabled = base.EventFiringEnabled;
				base.EventFiringEnabled = false;
				ULS.SendTraceTag(2364697u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Error during item add. Message -- {0}; StackTrace -- {1} ", ex.ToString(), ex.StackTrace);
				sPListItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Error);
				sPListItem["ConfigNotes"] = ex.Message;
				sPListItem.Update();
				base.EventFiringEnabled = eventFiringEnabled;
				return;
			}
		}
		try
		{
			if (!properties.Web.UserIsWebAdmin)
			{
				bool eventFiringEnabled = base.EventFiringEnabled;
				base.EventFiringEnabled = false;
				ULS.SendTraceTag(2364698u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "User does not have access to import search settings.");
				sPListItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Error);
				sPListItem["ConfigNotes"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfig_AccessDenied);
				sPListItem.Update();
				base.EventFiringEnabled = eventFiringEnabled;
			}
			else
			{
				ImportSettings(properties, listEventType, sPListItem);
			}
		}
		catch (Exception ex2)
		{
			bool eventFiringEnabled = base.EventFiringEnabled;
			base.EventFiringEnabled = false;
			ULS.SendTraceTag(2364699u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Error during item add. Message -- {0}; StackTrace -- {1} ", ex2.ToString(), ex2.StackTrace);
			sPListItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Error);
			sPListItem["ConfigNotes"] = ex2.Message;
			sPListItem.Update();
			base.EventFiringEnabled = eventFiringEnabled;
		}
	}

	private void ImportSettings(SPItemEventProperties properties, ListEventType listEventType, SPListItem listItem)
	{
		try
		{
			SPFile file = listItem.File;
			if (file.Exists)
			{
				string searchConfiguration = ReadConfigFile(file);
				bool eventFiringEnabled;
				if (listItem["Scope"] == null)
				{
					if (listEventType == ListEventType.ItemAdd)
					{
						ULS.SendTraceTag(2134992u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ImportSearchSettings: Scope field is not set in the list. Ignoring the add event. This implies that the add is fired for file addition before properties are updated.");
						return;
					}
					eventFiringEnabled = base.EventFiringEnabled;
					base.EventFiringEnabled = false;
					ULS.SendTraceTag(2175891u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ImportSearchSettings: Scope field is not set for the listitem for an Update event. This is incorrect.");
					listItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Error);
					listItem["ConfigNotes"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_MissingScope);
					listItem.Update();
					base.EventFiringEnabled = eventFiringEnabled;
					return;
				}
				string text = listItem["Scope"].ToString();
				SearchObjectLevel result;
				if (text.Equals(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigScope_Tenant), StringComparison.OrdinalIgnoreCase))
				{
					if (properties.Site.AdministrationSiteType != SPAdministrationSiteType.TenantAdministration)
					{
						throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_InvalidTenantScope));
					}
					result = SearchObjectLevel.SPSiteSubscription;
				}
				else if (!Enum.TryParse<SearchObjectLevel>(text, ignoreCase: true, out result))
				{
					ULS.SendTraceTag(2098146u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Scope specified is incorrect - ", text);
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectSearchObjectLevel));
				}
				eventFiringEnabled = base.EventFiringEnabled;
				base.EventFiringEnabled = false;
				listItem["ConfigNotes"] = string.Empty;
				listItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Importing);
				listItem.Update();
				SearchObjectOwner owningScope = new SearchObjectOwner(result, properties.Web);
				SearchConfigurationPortability searchConfigurationPortability = new SearchConfigurationPortability(properties.Site, applySPORestrictions: true);
				searchConfigurationPortability.ImportSearchConfiguration(owningScope, searchConfiguration);
				listItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Success);
				listItem["ConfigNotes"] = searchConfigurationPortability.ImportWarnings;
				listItem.Update();
				base.EventFiringEnabled = eventFiringEnabled;
			}
			else
			{
				ULS.SendTraceTag(2110043u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Config file does not exist in the list item. ID: {0}, Name: {1}, Url: {2}", listItem.ID, listItem.Name, listItem.Url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1974668u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Error during item add. Message -- {0}; StackTrace -- {1} ", ex.ToString(), ex.StackTrace);
			properties.ErrorMessage = $"Error during item add {ex.Message}";
			if (listItem != null)
			{
				bool eventFiringEnabled = base.EventFiringEnabled;
				base.EventFiringEnabled = false;
				listItem["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Error);
				listItem["ConfigNotes"] = ex.Message;
				listItem.Update();
				base.EventFiringEnabled = eventFiringEnabled;
			}
		}
	}

	private static string ReadConfigFile(SPFile searchConfigFile)
	{
		if (string.Equals(Path.GetExtension(searchConfigFile.Name), ".gz", StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(2487712u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Config file appears to be GZipped. Decompressing for import.");
			using GZipStream stream = new GZipStream(searchConfigFile.OpenBinaryStream(), CompressionMode.Decompress);
			using StreamReader streamReader = new StreamReader(stream, Encoding.UTF8);
			return streamReader.ReadToEnd();
		}
		return Encoding.UTF8.GetString(searchConfigFile.OpenBinary());
	}
}
