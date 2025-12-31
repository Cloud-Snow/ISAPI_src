using System;
using System.IO;
using System.Reflection;
using System.Text;
using System.Web.UI.WebControls.WebParts;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.Publishing;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.SharePoint.ClientExtensions;

internal class AutoGenFormEventHandler
{
	private Type bfwpType;

	private Microsoft.SharePoint.WebPartPages.WebPart bfwpObject;

	private Type formsServiceType;

	public void UpsizeVirtualList(SPWeb currentWeb, BusinessEntityMetadata businessEntity)
	{
		if (currentWeb == null)
		{
			throw new ArgumentNullException("currentWeb");
		}
		if (string.IsNullOrEmpty(businessEntity.entityName))
		{
			throw new InvalidOperationException(Resources.ResourceManager.GetString("EventHandlerEntityNameNullOrEmpty"));
		}
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.UpsizeVirtualList"))
		{
			string text = "newifs.aspx";
			string text2 = "editifs.aspx";
			string text3 = "displayifs.aspx";
			string fileName = text3;
			string xsnLocation = businessEntity.xsnLocation;
			int length = xsnLocation.IndexOf("/Item", StringComparison.OrdinalIgnoreCase);
			string text4 = xsnLocation.Substring(0, length);
			string fileName2 = Path.GetFileName(xsnLocation);
			SPList list = currentWeb.GetList(currentWeb.ServerRelativeUrl.TrimEnd('/') + '/' + text4);
			if (!list.DoesUserHavePermissions(SPBasePermissions.ManageLists, checkFolder: true))
			{
				throw new InvalidOperationException(Resources.ResourceManager.GetString("VirtualListUpSizingErrAccessToVLDenied"));
			}
			SPFile file = currentWeb.GetFile(businessEntity.xsnLocation);
			BrowserEnableFormTemplate(currentWeb, file);
			SPFolder parentFolder = file.ParentFolder;
			SPSite site = currentWeb.Site;
			SPFile sPFile = CreatePageBasedOnTemplate(parentFolder, fileName, site.CompatibilityLevel);
			if (!sPFile.Exists)
			{
				throw new FileNotFoundException(Resources.ResourceManager.GetString("EventHandlerNewLayoutPageNotFound"));
			}
			businessEntity = ConfigureMainWebPart(currentWeb, businessEntity, file, sPFile, list.ID, PAGETYPE.PAGE_DISPLAYFORM);
			foreach (SPContentType contentType in list.ContentTypes)
			{
				if (contentType.Name == "Item")
				{
					contentType.ResourceFolder.Properties["_ipfs_infopathenabled"] = "true";
					contentType.ResourceFolder.Properties["_ipfs_solutionName"] = fileName2;
					contentType.ResourceFolder.Update();
					break;
				}
			}
			SPServiceContext context = SPServiceContext.GetContext(site);
			AdministrationMetadataCatalog administrationMetadataCatalog = BdcServiceApplicationHelper.GetAdministrationMetadataCatalog(context);
			Entity entity = administrationMetadataCatalog.GetEntity(list.DataSource.GetProperty(EntityTransmogrifier.PropertyNameEntityNamespace), list.DataSource.GetProperty(EntityTransmogrifier.PropertyNameEntityName));
			SPFile sPFile2 = sPFile;
			SPFile sPFile3 = sPFile;
			if (EntityHasMethodInstances(entity, MethodInstanceType.Creator))
			{
				sPFile2 = CreatePageBasedOnTemplate(parentFolder, text, site.CompatibilityLevel);
				if (!sPFile2.Exists)
				{
					throw new FileNotFoundException(Resources.ResourceManager.GetString("EventHandlerNewLayoutPageNotFound"));
				}
				businessEntity = ConfigureMainWebPart(currentWeb, businessEntity, file, sPFile2, list.ID, PAGETYPE.PAGE_NEWFORM);
				list.RootFolder.Update();
			}
			if (EntityHasMethodInstances(entity, MethodInstanceType.Updater))
			{
				sPFile3 = CreatePageBasedOnTemplate(parentFolder, text2, site.CompatibilityLevel);
				if (!sPFile3.Exists)
				{
					throw new FileNotFoundException(Resources.ResourceManager.GetString("EventHandlerNewLayoutPageNotFound"));
				}
				businessEntity = ConfigureMainWebPart(currentWeb, businessEntity, file, sPFile3, list.ID, PAGETYPE.PAGE_EDITFORM);
				list.RootFolder.Update();
			}
			list.RootFolder.Update();
			if (EntityHasMethodInstances(entity, MethodInstanceType.Creator))
			{
				list.DefaultNewFormUrl = SPUrlUtility.CombineUrl(parentFolder.Url, text);
			}
			if (EntityHasMethodInstances(entity, MethodInstanceType.Updater))
			{
				list.DefaultEditFormUrl = SPUrlUtility.CombineUrl(parentFolder.Url, text2);
			}
			list.DefaultDisplayFormUrl = SPUrlUtility.CombineUrl(parentFolder.Url, text3);
		}
	}

	private void BrowserEnableFormTemplate(SPWeb currentWeb, SPFile formTemplate)
	{
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.Upsizing.BrowserEnableFormTemplate"))
		{
			if (formsServiceType == null)
			{
				LoadBFWP();
			}
			if (bfwpObject == null || bfwpType == null || formsServiceType == null)
			{
				throw new InvalidOperationException(Resources.GetVersionedString15(currentWeb.Site, "VirtualListUpSizingErrIPFSNotPresent"));
			}
			if (formTemplate.Exists)
			{
				try
				{
					MethodInfo method = typeof(SPServiceCollection).GetMethod("GetValue", new Type[0]);
					if (method == null)
					{
						throw new InvalidOperationException("GetValue");
					}
					MethodInfo methodInfo = method.MakeGenericMethod(formsServiceType);
					if (methodInfo == null)
					{
						throw new InvalidOperationException("MakeGenericMethod");
					}
					object obj = methodInfo.Invoke(SPFarm.Local.Services, null);
					MethodInfo method2 = formsServiceType.GetMethod("BrowserEnableUserFormTemplate");
					if (method2 == null)
					{
						throw new InvalidOperationException("BrowserEnableUserFormTemplate");
					}
					if (obj != null)
					{
						try
						{
							method2.Invoke(obj, new object[1] { formTemplate });
							return;
						}
						catch (TargetInvocationException ex)
						{
							if (ex.InnerException is UnsupportedFeatureException)
							{
								throw new InvalidOperationException(Resources.GetVersionedString15(currentWeb.Site, "VirtualListUpSizingErrIPFSNotPresent"));
							}
							return;
						}
					}
					return;
				}
				catch (TargetInvocationException ex2)
				{
					ULS.SendExceptionTag(842429289u, ULSCat.msoulscat_SPS_BusinessData, ex2, "OBA event hanlder failed to invoke method BrowserEnableUserFormTemplate.");
					throw;
				}
			}
			throw new FileNotFoundException(Resources.ResourceManager.GetString("EventHandlerFormTemplateNotFound"));
		}
	}

	private BusinessEntityMetadata ConfigureMainWebPart(SPWeb currentWeb, BusinessEntityMetadata businessEntity, SPFile formTemplate, SPFile pageFile, Guid listId, PAGETYPE pageType)
	{
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.Upsizing.ConfigureMainWebPart"))
		{
			using SPLimitedWebPartManager sPLimitedWebPartManager = pageFile.GetLimitedWebPartManager(PersonalizationScope.Shared);
			if (sPLimitedWebPartManager == null)
			{
				throw new InvalidOperationException(Resources.ResourceManager.GetString("EventHandlerWebPartManagerNotFound"));
			}
			if (businessEntity.isMain)
			{
				if (bfwpObject == null || bfwpType == null)
				{
					LoadBFWP();
				}
				if (bfwpObject == null || bfwpType == null || formsServiceType == null)
				{
					throw new InvalidOperationException(Resources.ResourceManager.GetString("EventHandlerAssemblyOrTypeNotLoaded"));
				}
				PropertyInfo property = bfwpType.GetProperty("FormLocation");
				if (property == null)
				{
					throw new InvalidOperationException("FormLocation");
				}
				string text = currentWeb.Url + "/" + formTemplate.Url;
				property.SetValue(bfwpObject, text, null);
				PropertyInfo property2 = bfwpType.GetProperty("Title");
				if (property2 == null)
				{
					throw new InvalidOperationException("Title");
				}
				property2.SetValue(bfwpObject, businessEntity.entityName, null);
				PropertyInfo property3 = bfwpType.GetProperty("SubmitBehavior");
				if (property3 == null)
				{
					throw new InvalidOperationException("SubmitBehavior");
				}
				object value = Enum.Parse(property3.PropertyType, "Close");
				property3.SetValue(bfwpObject, value, null);
				PropertyInfo property4 = bfwpType.GetProperty("ListFormMode");
				if (property4 == null)
				{
					throw new InvalidOperationException("ListFormMode");
				}
				object value2 = Enum.Parse(property4.PropertyType, (pageType == PAGETYPE.PAGE_DISPLAYFORM) ? "ReadOnly" : "Editable");
				property4.SetValue(bfwpObject, value2, null);
				bfwpObject.ChromeType = PartChromeType.None;
				IListWebPart listWebPart = (IListWebPart)bfwpObject;
				listWebPart.ListId = listId;
				listWebPart.PageType = pageType;
				RemoveWebPart(currentWeb, sPLimitedWebPartManager, property, text);
				sPLimitedWebPartManager.AddWebPart(bfwpObject, "FullPage", 0);
			}
			else
			{
				sPLimitedWebPartManager.AddWebPart(BuildListViewWebPart(businessEntity, currentWeb), "FullPage", 0);
			}
		}
		return businessEntity;
	}

	private static void RemoveWebPart(SPWeb currentWeb, SPLimitedWebPartManager wpManager, PropertyInfo propXsnLocation, string vlLocation)
	{
		bool flag;
		do
		{
			flag = true;
			foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in wpManager.WebParts)
			{
				if (!webPart.GetType().FullName.Equals("Microsoft.Office.InfoPath.Server.Controls.WebUI.BrowserFormWebPart", StringComparison.Ordinal) || !(propXsnLocation.GetValue(webPart, null) is string text))
				{
					continue;
				}
				string serverRelativeUrlFromPrefixedUrl = SPUtility.GetServerRelativeUrlFromPrefixedUrl(text);
				string text2 = ((!text.StartsWith(SPUtility.WebRelativeUrlPrefix, StringComparison.OrdinalIgnoreCase)) ? currentWeb.Site.MakeFullUrl(serverRelativeUrlFromPrefixedUrl) : SPUrlUtility.CombineUrl(currentWeb.Url, serverRelativeUrlFromPrefixedUrl));
				if (Uri.IsWellFormedUriString(text2, UriKind.Absolute) && Uri.IsWellFormedUriString(vlLocation, UriKind.Absolute))
				{
					Uri uri = new Uri(text2);
					Uri uri2 = new Uri(vlLocation);
					if (Uri.Compare(uri, uri2, UriComponents.Path, UriFormat.Unescaped, StringComparison.OrdinalIgnoreCase) == 0)
					{
						wpManager.DeleteWebPart(webPart);
						flag = false;
						break;
					}
				}
				else if (Uri.IsWellFormedUriString(Uri.EscapeUriString(text2), UriKind.Absolute) && Uri.IsWellFormedUriString(Uri.EscapeUriString(vlLocation), UriKind.Absolute))
				{
					Uri uri3 = new Uri(Uri.EscapeUriString(text2));
					Uri uri4 = new Uri(Uri.EscapeUriString(vlLocation));
					if (Uri.Compare(uri3, uri4, UriComponents.Path, UriFormat.UriEscaped, StringComparison.OrdinalIgnoreCase) == 0)
					{
						wpManager.DeleteWebPart(webPart);
						flag = false;
						break;
					}
				}
			}
		}
		while (!flag);
	}

	private static bool EntityHasMethodInstances(Entity ent, MethodInstanceType methodInstanceType)
	{
		foreach (MethodInstance methodInstance in ent.MethodInstances)
		{
			if (methodInstance.MethodInstanceType == methodInstanceType)
			{
				return true;
			}
		}
		return false;
	}

	private static SPFile CreatePageBasedOnTemplate(SPFolder layoutGallery, string fileName, int compatibilityLevel)
	{
		string path = SPUtility.GetVersionedGenericSetupPath("Template", compatibilityLevel) + "\\Features\\ObaContentTypes\\spstd1.aspx";
		byte[] file = null;
		using (FileStream fileStream = new FileStream(path, FileMode.Open, FileAccess.Read))
		{
			using BinaryReader binaryReader = new BinaryReader(fileStream);
			file = binaryReader.ReadBytes((int)fileStream.Length);
		}
		return layoutGallery.Files.Add(fileName, file, overwrite: true);
	}

	private XsltListViewWebPart BuildListViewWebPart(BusinessEntityMetadata businessEntity, SPWeb currentWeb)
	{
		XsltListViewWebPart xsltListViewWebPart = new XsltListViewWebPart();
		xsltListViewWebPart.Title = businessEntity.entityName;
		xsltListViewWebPart.ListDisplayName = businessEntity.listDisplayName;
		StringBuilder stringBuilder = new StringBuilder(250);
		stringBuilder.Length = 0;
		stringBuilder.Append(currentWeb.Url);
		if (!businessEntity.listUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase) && !currentWeb.Url.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			stringBuilder.Append("/");
		}
		stringBuilder.Append(businessEntity.listUrl);
		xsltListViewWebPart.ListUrl = stringBuilder.ToString();
		xsltListViewWebPart.ListName = businessEntity.listName;
		xsltListViewWebPart.WebId = currentWeb.ID;
		return xsltListViewWebPart;
	}

	private void LoadBFWP()
	{
		Assembly assembly = Assembly.Load("Microsoft.Office.InfoPath.Server, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c");
		if (!(assembly == null))
		{
			bfwpType = assembly.GetType("Microsoft.Office.InfoPath.Server.Controls.WebUI.BrowserFormWebPart");
			if (!(bfwpType == null))
			{
				bfwpObject = Activator.CreateInstance(bfwpType) as Microsoft.SharePoint.WebPartPages.WebPart;
				formsServiceType = assembly.GetType("Microsoft.Office.InfoPath.Server.Administration.FormsService");
			}
		}
	}
}
