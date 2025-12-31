using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web.UI.WebControls.WebParts;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ProfileProvisioner
{
	private const string TemplateFileName = "BusinessDataProfileTemplate.aspx";

	private const string TemplatePath = "template\\layouts";

	private const string BdcFolderName = "_bdc";

	private const string ProfileFileExtension = ".aspx";

	private const string DetailsWebPartZone = "TopZone";

	private const string AssociationWebPartZone = "BottomZone";

	private const string HideOnProfilePageKeyName = "HideOnProfilePage";

	private const int MaximumFileNameNumber = 999;

	private BdcServiceApplicationProxy bdcServiceApplicationProxy;

	private AdministrationMetadataCatalog administrationMetadataCatalog;

	public ProfileProvisioner(BdcServiceApplicationProxy bdcServiceApplicationProxy, AdministrationMetadataCatalog administrationMetadataCatalog)
	{
		if (bdcServiceApplicationProxy == null)
		{
			throw new ArgumentNullException("bdcServiceApplicationProxy");
		}
		if (administrationMetadataCatalog == null)
		{
			throw new ArgumentNullException("administrationMetadataCatalog");
		}
		this.bdcServiceApplicationProxy = bdcServiceApplicationProxy;
		this.administrationMetadataCatalog = administrationMetadataCatalog;
	}

	public ProfileProvisioner(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		bdcServiceApplicationProxy = ProfilePagesBdcAccessor.GetDefaultBdcServiceApplicationProxy(serviceContext);
		administrationMetadataCatalog = ProfilePagesBdcAccessor.GetDefaultAdministrationMetadataCatalog(serviceContext);
		if (bdcServiceApplicationProxy == null || administrationMetadataCatalog == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.BDC_NoBdcServiceInContext), "serviceContext");
		}
	}

	internal ProfileProvisioner(string appIdQueryString)
	{
		if (!string.IsNullOrEmpty(appIdQueryString))
		{
			bdcServiceApplicationProxy = ProfilePagesBdcAccessor.GetBdcServiceApplicationProxy(appIdQueryString);
			if (bdcServiceApplicationProxy != null)
			{
				administrationMetadataCatalog = bdcServiceApplicationProxy.GetAdministrationMetadataCatalog();
			}
		}
	}

	public void CreateProfilePage(string entityNamespace, string entityName)
	{
		if (string.IsNullOrEmpty(entityNamespace))
		{
			throw new ArgumentNullException("entityNamespace");
		}
		if (string.IsNullOrEmpty(entityName))
		{
			throw new ArgumentNullException("entityName");
		}
		ProfilePagesBdcAccessor profilePagesBdcAccessor;
		try
		{
			profilePagesBdcAccessor = new ProfilePagesBdcAccessor(entityNamespace, entityName, administrationMetadataCatalog);
		}
		catch (Microsoft.SharePoint.BusinessData.Administration.MetadataObjectNotFoundException inner)
		{
			ULS.SendTraceTag(1668964915u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to provision profile page because the external content type specified could not be found.");
			string message = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrMissingEntity);
			throw new ProfileProvisionException(message, inner);
		}
		string hostUrl = ProfilePagesBdcAccessor.GetHostUrl(administrationMetadataCatalog);
		if (string.IsNullOrEmpty(hostUrl))
		{
			ULS.SendTraceTag(1668964916u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to provision profile page because the profile host URL was not specified.");
			string message2 = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrMissingHostUrl);
			throw new ProfileProvisionHostSiteException(message2);
		}
		ValidateHost(hostUrl);
		ULS.SendTraceTag(1668964917u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Started creating profile page for external content type '{0}' in namespace '{1}'.", entityName, entityNamespace);
		using (SPSite sPSite = new SPSite(hostUrl))
		{
			using SPWeb sPWeb = sPSite.OpenWeb();
			if (!sPWeb.DoesUserHavePermissions(SPBasePermissions.Open | SPBasePermissions.AddAndCustomizePages))
			{
				throw new ProfileProvisionHostSiteException(StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrAccessDenied));
			}
			string str = ReplaceInvalidFileChars(entityNamespace, '_');
			str = SPEncode.UrlEncodeAsUrl(str, encodeUnicodeCharacters: true);
			str = TruncateUrlEncodedString(str, 128);
			string profileFolder = SPUrlUtility.CombineUrl("_bdc", str);
			string fileName = GetFileName(profilePagesBdcAccessor.Entity, str, entityName, sPWeb);
			SPFile sPFile = CopyPageTemplate(profileFolder, fileName, sPWeb);
			try
			{
				ModifyWebParts(profilePagesBdcAccessor, sPFile);
			}
			catch (Microsoft.SharePoint.BusinessData.Administration.MetadataException ex)
			{
				HandleMetadataError(ex);
			}
			catch (Microsoft.BusinessData.MetadataModel.MetadataException ex2)
			{
				HandleMetadataError(ex2);
			}
			catch (BdcException ex3)
			{
				HandleMetadataError(ex3);
			}
			string uriString = SPUrlUtility.CombineUrl(sPWeb.Url, sPFile.Url);
			profilePagesBdcAccessor.SetDefaultAction(new Uri(uriString), sPWeb);
		}
		ULS.SendTraceTag(1668964918u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Finished creating profile page for external content type '{0}' in namespace '{1}'.", entityName, entityNamespace);
	}

	public Uri GetHostSiteUri()
	{
		Uri result = null;
		string hostUrl = ProfilePagesBdcAccessor.GetHostUrl(administrationMetadataCatalog);
		if (!string.IsNullOrEmpty(hostUrl))
		{
			result = new Uri(hostUrl);
		}
		return result;
	}

	public void SetHostSiteUri(Uri hostSiteUri)
	{
		try
		{
			string hostUrl = ((!(hostSiteUri == null)) ? hostSiteUri.ToString() : string.Empty);
			ProfilePagesBdcAccessor.SetHostUrl(hostUrl, bdcServiceApplicationProxy, administrationMetadataCatalog);
		}
		catch (ProfileProvisionException ex)
		{
			throw new ArgumentException(ex.Message, "hostSiteUri", ex);
		}
	}

	internal bool ValidateHost(string hostUrl)
	{
		bool flag = false;
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		try
		{
			hostUrl = SPUrlUtility.CombineUrl(hostUrl, "/");
			string message;
			string clientMessage;
			if (Uri.TryCreate(hostUrl, UriKind.Absolute, out var result))
			{
				try
				{
					sPSite = new SPSite(hostUrl);
					Uri uri = new Uri(SPUrlUtility.CombineUrl(sPSite.Url, "/"));
					UriBuilder uriBuilder = new UriBuilder(result);
					uriBuilder.Host = uri.Host;
					result = uriBuilder.Uri;
					Uri uri2 = uri.MakeRelativeUri(result);
					string strUrl = SPEncode.UrlDecodeAsUrl(uri2.ToString());
					sPWeb = sPSite.OpenWeb(strUrl);
					if (!sPWeb.Exists)
					{
						message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrSiteNotExist), new object[1] { hostUrl });
						clientMessage = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrSiteNotExist_Client);
						throw new ProfileProvisionHostSiteException(message, clientMessage);
					}
					SPServiceContext context = SPServiceContext.GetContext(sPSite);
					BdcServiceApplicationProxy bdcServiceApplicationProxy = (BdcServiceApplicationProxy)context.GetDefaultProxy(typeof(BdcServiceApplicationProxy));
					if (!(this.bdcServiceApplicationProxy != null) || !(bdcServiceApplicationProxy != null) || !(this.bdcServiceApplicationProxy.GetServiceApplicationId() == bdcServiceApplicationProxy.GetServiceApplicationId()))
					{
						message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrMetadataCatalogNotMatch), new object[1] { hostUrl });
						clientMessage = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrBDCMismatch_Client);
						throw new ProfileProvisionHostSiteException(message, clientMessage);
					}
					return true;
				}
				catch (FileNotFoundException)
				{
					message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrSiteNotExist), new object[1] { hostUrl });
					clientMessage = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrSiteNotExist_Client);
					throw new ProfileProvisionHostSiteException(message, clientMessage);
				}
			}
			message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrInvalidHostUrl), new object[1] { hostUrl });
			clientMessage = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrInvalidHostUrl_Client);
			throw new ProfileProvisionHostSiteException(message, clientMessage);
		}
		catch (UnauthorizedAccessException inner)
		{
			string message = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrAccessDenied);
			throw new ProfileProvisionHostSiteException(message, inner);
		}
		finally
		{
			sPWeb?.Dispose();
			sPSite?.Dispose();
		}
	}

	private static Microsoft.SharePoint.WebControls.BdcDataSource CreateBdcDataSource(Microsoft.SharePoint.BusinessData.Administration.Entity entity, string lobSystemInstanceName, Microsoft.SharePoint.WebControls.BdcDataSourceMode mode)
	{
		Microsoft.SharePoint.WebControls.BdcDataSource bdcDataSource = new Microsoft.SharePoint.WebControls.BdcDataSource();
		bdcDataSource.EntityName = entity.Name;
		bdcDataSource.EntityNamespace = entity.Namespace;
		bdcDataSource.EntityId = entity.Id;
		bdcDataSource.LobSystemInstanceName = lobSystemInstanceName;
		bdcDataSource.Mode = mode;
		return bdcDataSource;
	}

	private static bool CheckFileExistance(string fileName, SPWeb web)
	{
		SPFile file = web.GetFile(fileName);
		return file.Exists;
	}

	private static SPFile CopyPageTemplate(string profileFolder, string pageFileName, SPWeb web)
	{
		SPFile sPFile = null;
		SPFolder folder = web.GetFolder("_bdc");
		if (!folder.Exists)
		{
			folder = web.Folders.Add("_bdc");
		}
		SPFolder folder2 = web.GetFolder(profileFolder);
		if (!folder2.Exists)
		{
			folder2 = web.Folders.Add(profileFolder);
		}
		string path = Path.Combine(SPUtility.GetVersionedGenericSetupPath("template\\layouts", web.Site.CompatibilityLevel), "BusinessDataProfileTemplate.aspx");
		using FileStream file = new FileStream(path, FileMode.Open, FileAccess.Read);
		SPFile file2 = web.GetFile(pageFileName);
		if (file2.Exists)
		{
			file2.Delete();
		}
		return web.Files.Add(pageFileName, file, overwrite: true);
	}

	private static void HandleMetadataError(Exception ex)
	{
		string message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrMetadataError), new object[1] { ex.Message });
		ULS.SendTraceTag(1668964919u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to provision profile page because of an error in the BDC Model. {0}", ex.Message);
		throw new ProfileProvisionException(message, ex);
	}

	private static string GetFileName(Microsoft.SharePoint.BusinessData.Administration.Entity entity, string encodedEntityNamespace, string entityName, SPWeb web)
	{
		string text = null;
		Microsoft.SharePoint.BusinessData.Administration.Action action = null;
		try
		{
			if (entity.ContainsDefaultAction())
			{
				action = entity.DefaultAction;
			}
		}
		catch (Microsoft.SharePoint.BusinessData.Administration.MetadataObjectNotFoundException)
		{
		}
		if (action != null && string.Equals(action.Name, "View Profile", StringComparison.Ordinal) && Uri.TryCreate(action.Url, UriKind.Absolute, out var result))
		{
			string leftPart = result.GetLeftPart(UriPartial.Path);
			try
			{
				using SPSite sPSite = new SPSite(leftPart);
				using SPWeb sPWeb = sPSite.OpenWeb();
				try
				{
					if (sPWeb.ID == web.ID)
					{
						string[] segments = result.Segments;
						if (checked(segments.Length > 2 && string.Equals(segments[segments.Length - 3], "_bdc" + '/', StringComparison.OrdinalIgnoreCase) && string.Equals(segments[segments.Length - 2], encodedEntityNamespace + '/', StringComparison.OrdinalIgnoreCase)))
						{
							text = leftPart;
						}
					}
				}
				catch (SqlException)
				{
				}
			}
			catch (FileNotFoundException)
			{
			}
		}
		if (text == null)
		{
			text = GetUniqueFileName(encodedEntityNamespace, entityName, web);
		}
		return text;
	}

	private static string GetUniqueFileName(string encodedEntityNamespace, string entityName, SPWeb web)
	{
		string result = null;
		string str = ReplaceInvalidFileChars(entityName, '_');
		str = SPEncode.UrlEncodeAsUrl(str, encodeUnicodeCharacters: true);
		checked
		{
			int maxLength = 124 - ".aspx".Length;
			str = TruncateUrlEncodedString(str, maxLength);
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("_bdc");
			stringBuilder.Append('/');
			stringBuilder.Append(encodedEntityNamespace);
			stringBuilder.Append('/');
			stringBuilder.Append(str);
			string value = stringBuilder.ToString();
			int i;
			for (i = 1; i <= 999; i++)
			{
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.Append(value);
				stringBuilder2.Append('_');
				stringBuilder2.Append(i);
				stringBuilder2.Append(".aspx");
				string text = stringBuilder2.ToString();
				if (!CheckFileExistance(text, web))
				{
					result = text;
					break;
				}
			}
			if (i > 999)
			{
				ULS.SendTraceTag(1668964920u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to provision profile page because there are too many profile page versions.");
				string message = StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrVersionOverflow);
				throw new ProfileProvisionException(message);
			}
			return result;
		}
	}

	private static void ModifyWebParts(ProfilePagesBdcAccessor accessor, SPFile profilePageFile)
	{
		using SPLimitedWebPartManager sPLimitedWebPartManager = profilePageFile.GetLimitedWebPartManager(PersonalizationScope.Shared);
		List<System.Web.UI.WebControls.WebParts.WebPart> list = new List<System.Web.UI.WebControls.WebParts.WebPart>();
		Microsoft.SharePoint.BusinessData.Administration.View defaultSpecificFinderView = accessor.Entity.GetDefaultSpecificFinderView();
		List<string> list2 = new List<string>();
		foreach (Microsoft.SharePoint.BusinessData.Administration.TypeDescriptor field in defaultSpecificFinderView.Fields)
		{
			list2.Add(field.Name);
		}
		MethodInstance methodInstance = null;
		MethodInstanceCollection methodInstances = accessor.Entity.GetMethodInstances(MethodInstanceType.SpecificFinder);
		using (IEnumerator<MethodInstance> enumerator2 = methodInstances.GetEnumerator())
		{
			if (enumerator2.MoveNext())
			{
				MethodInstance current2 = enumerator2.Current;
				methodInstance = current2;
			}
		}
		if (methodInstance == null)
		{
			ULS.SendTraceTag(1668964921u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to provision profile page because the external content type with name '{0}' in namespace '{1}' has no valid specific finder.", accessor.Entity.Name, accessor.Entity.Namespace);
			string message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrMissingSpecificFinder), new object[2]
			{
				accessor.Entity.Name,
				accessor.Entity.Namespace
			});
			throw new ProfileProvisionException(message);
		}
		List<string> list3 = new List<string>();
		list3.Add("View Profile");
		string systemInstanceName = accessor.SystemInstanceName;
		BusinessDataDetailsWebPart businessDataDetailsWebPart = new BusinessDataDetailsWebPart();
		businessDataDetailsWebPart.DeselectedActions = list3;
		businessDataDetailsWebPart.EntityNamespace = accessor.Entity.Namespace;
		businessDataDetailsWebPart.EntityName = accessor.Entity.Name;
		businessDataDetailsWebPart.LobSystemInstanceName = systemInstanceName;
		businessDataDetailsWebPart.Title = (accessor.Entity.ContainsLocalizedDisplayName() ? accessor.Entity.LocalizedDisplayName : accessor.Entity.DefaultDisplayName);
		businessDataDetailsWebPart.Fields = list2;
		businessDataDetailsWebPart.DataSources.Add(CreateBdcDataSource(accessor.Entity, systemInstanceName, Microsoft.SharePoint.WebControls.BdcDataSourceMode.Item));
		sPLimitedWebPartManager.AddWebPart(businessDataDetailsWebPart, "TopZone", 0);
		sPLimitedWebPartManager.SaveChanges(businessDataDetailsWebPart);
		BusinessDataItemBuilder businessDataItemBuilder = new BusinessDataItemBuilder();
		sPLimitedWebPartManager.AddWebPart(businessDataItemBuilder, "TopZone", 0);
		sPLimitedWebPartManager.SaveChanges(businessDataItemBuilder);
		foreach (Association association in accessor.Associations)
		{
			bool flag = false;
			PropertyCollection properties = association.Method.Properties;
			foreach (Property item in properties)
			{
				if (item.Name == "HideOnProfilePage")
				{
					bool? flag2 = item.Value as bool?;
					if (flag2.HasValue)
					{
						flag = flag2.Value;
					}
				}
			}
			if (!flag && association.MethodInstanceType == MethodInstanceType.AssociationNavigator)
			{
				Microsoft.SharePoint.BusinessData.Administration.Entity entity = association.DestinationEntityReference.GetEntity();
				string associatedLSIName = GetAssociatedLSIName(entity, systemInstanceName);
				BusinessDataAssociationWebPart businessDataAssociationWebPart = new BusinessDataAssociationWebPart();
				businessDataAssociationWebPart.AssociationName = association.Name;
				businessDataAssociationWebPart.EntityNamespace = entity.Namespace;
				businessDataAssociationWebPart.EntityName = entity.Name;
				businessDataAssociationWebPart.LobSystemInstanceName = associatedLSIName;
				businessDataAssociationWebPart.Title = (association.ContainsLocalizedDisplayName() ? association.LocalizedDisplayName : association.DefaultDisplayName);
				businessDataAssociationWebPart.DataSources.Add(CreateBdcDataSource(entity, associatedLSIName, Microsoft.SharePoint.WebControls.BdcDataSourceMode.AssociationList));
				businessDataAssociationWebPart.ParameterBindings = "<ParameterBinding Name=\"dvt_fieldsort\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_sortfield\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_sortdir\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_sorttype\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_filterfield\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_filterval\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_filtertype\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_firstrow\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_nextpagedata\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_apos\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"filterParam\" Location=\"Postback;Connection\"/><ParameterBinding Name=\"dvt_1_form_selectkey\" Location=\"Postback;Connection\"/>";
				list.Add(businessDataAssociationWebPart);
				sPLimitedWebPartManager.AddWebPart(businessDataAssociationWebPart, "BottomZone", 0);
				sPLimitedWebPartManager.SaveChanges(businessDataAssociationWebPart);
			}
		}
		ProviderConnectionPoint providerConnectionPoint = sPLimitedWebPartManager.GetProviderConnectionPoints(businessDataItemBuilder)[0];
		ConsumerConnectionPoint consumerConnectionPoint = sPLimitedWebPartManager.GetConsumerConnectionPoints(businessDataDetailsWebPart)[0];
		sPLimitedWebPartManager.SPConnectWebParts(businessDataItemBuilder, providerConnectionPoint, businessDataDetailsWebPart, consumerConnectionPoint);
		ProviderConnectionPoint providerConnectionPoint2 = sPLimitedWebPartManager.GetProviderConnectionPoints(businessDataDetailsWebPart)[0];
		foreach (System.Web.UI.WebControls.WebParts.WebPart item2 in list)
		{
			ConsumerConnectionPoint consumerConnectionPoint2 = sPLimitedWebPartManager.GetConsumerConnectionPoints(item2)[0];
			sPLimitedWebPartManager.SPConnectWebParts(businessDataDetailsWebPart, providerConnectionPoint2, item2, consumerConnectionPoint2);
		}
	}

	private static string GetAssociatedLSIName(Microsoft.SharePoint.BusinessData.Administration.Entity entForLookup, string lobSystemInstanceName)
	{
		string result = null;
		if (entForLookup != null && !string.IsNullOrEmpty(lobSystemInstanceName))
		{
			LobSystemInstanceCollection lobSystemInstances = entForLookup.LobSystem.LobSystemInstances;
			if (lobSystemInstances != null)
			{
				List<string> list = new List<string>();
				foreach (Microsoft.SharePoint.BusinessData.Administration.LobSystemInstance item in lobSystemInstances)
				{
					list.Add(item.Name);
				}
				if (list.Count == 1)
				{
					result = list[0];
				}
				else
				{
					if (list.Count == 0)
					{
						string text = StringResourceManager.GetString(LocStringId.NoLSIForLookupField);
						ULS.SendTraceTag(1718956917u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, text);
						throw new ProfileProvisionException(text);
					}
					if (!list.Contains(lobSystemInstanceName))
					{
						string text2 = StringResourceManager.GetString(LocStringId.NoLSIForLookupField);
						ULS.SendTraceTag(1718956918u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, text2);
						throw new ProfileProvisionException(text2);
					}
					result = lobSystemInstanceName;
				}
			}
		}
		return result;
	}

	private static string ReplaceInvalidFileChars(string fileName, char replacementChar)
	{
		char[] invalidFileNameChars = Path.GetInvalidFileNameChars();
		char[] array = new char[7] { '~', '#', '%', '&', '{', '}', '.' };
		StringBuilder stringBuilder = new StringBuilder();
		foreach (char c in fileName)
		{
			char value = c;
			char[] array2 = invalidFileNameChars;
			foreach (char c2 in array2)
			{
				if (c == c2)
				{
					value = replacementChar;
					break;
				}
			}
			char[] array3 = array;
			foreach (char c3 in array3)
			{
				if (c == c3)
				{
					value = replacementChar;
					break;
				}
			}
			stringBuilder.Append(value);
		}
		return stringBuilder.ToString();
	}

	private static string TruncateUrlEncodedString(string str, int maxLength)
	{
		if (str.Length > maxLength)
		{
			str = checked((maxLength >= 2 && str[maxLength - 2] == '%') ? str.Substring(0, maxLength - 2) : ((maxLength < 1 || str[maxLength - 1] != '%') ? str.Substring(0, maxLength) : str.Substring(0, maxLength - 1)));
		}
		return str;
	}
}
