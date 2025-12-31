using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint;

[ClientCallableObjectFactory(ServerTypeId = "740c6a0b-85e2-48a0-a494-e0f1759d4aa7")]
internal class SPObjectFactory : ClientCallableObjectFactory
{
	internal const string GetCanonicalIdMethodName = "Microsoft.SharePoint.SPObjectFactory.GetCanonicalId";

	internal const string Farm = "farm";

	internal const string Site = "site";

	internal const string Web = "web";

	internal const string List = "list";

	internal const string ListItem = "item";

	internal const string View = "view";

	internal const string File = "file";

	internal const string Form = "form";

	internal const string Folder = "folder";

	internal const string Field = "field";

	internal const string Feature = "feature";

	internal const string UserCustomAction = "usercustomaction";

	internal const string ContentType = "contenttype";

	internal const string EventReceiver = "eventreceiver";

	internal const string User = "u";

	internal const string Group = "g";

	internal const string RoleDefinition = "rd";

	internal const string RoleAssignment = "ra";

	internal const string WebPartDefinition = "wpd";

	internal const string WorkflowTemplate = "wft";

	internal const string WorkflowAssociation = "wfa";

	internal const string RecycleBinItem = "recyclebinitem";

	internal const string NavigationNode = "navnode";

	internal const string FieldLink = "fl";

	internal const string FileVersion = "fi";

	internal const string PushNotificationSubscriber = "pns";

	internal const string AppInstance = "appinstance";

	internal const string TenantAppInstance = "tenantappinstance";

	internal const string AppSourceInfo = "appsourceinfo";

	internal const string Attachment = "at";

	internal const string ExternalAppPrincipal = "extappp";

	internal const string InternalAppPrincipal = "intapp";

	internal const string Audit = "audit";

	internal const string TimeZone = "timezone";

	internal const string GuidFormat = "D";

	private const char WebPartDefinitionIdSeparator = ',';

	private Dictionary<Guid, SPWeb> m_webCache = new Dictionary<Guid, SPWeb>();

	private Dictionary<string, SPList> m_listCache = new Dictionary<string, SPList>();

	private static char[] s_separator = new char[1] { ':' };

	private static char[] s_listItemSubSeparator = new char[1] { ',' };

	public override void Init(string[] objectIdHints)
	{
	}

	private static bool IsValidSite(SPSite site)
	{
		if (site == null)
		{
			ULS.SendTraceTag(6129873u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "site object is null");
			return false;
		}
		bool flag = site.ID == SPContext.Current.Site.ID || (site.SiteSubscription != null && SPContext.Current.Site.SiteSubscription != null && SPContext.Current.Site.SiteSubscription.Id.Equals(site.SiteSubscription.Id));
		if (!flag)
		{
			flag = SPAppContextSite.IsAccessAllowed(SPContext.Current.Site, site, site.ID.ToString());
		}
		else
		{
			ULS.SendTraceTag(6129874u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Site.Id = {0}, SPContext.Current.Site.Id = {1}, Site.SiteSubscription = {2}, SPContext.Current.Site.SiteSubscription = {3}", site.ID, SPContext.Current.Site.ID, site.SiteSubscription, SPContext.Current.Site.SiteSubscription);
		}
		return flag;
	}

	public override object GetObjectById(string id)
	{
		string[] array = id.Split(s_separator, StringSplitOptions.RemoveEmptyEntries);
		object obj = null;
		object obj2 = null;
		for (int i = 0; i < array.Length; i += 2)
		{
			if (i + 1 >= array.Length)
			{
				throw new ArgumentException(SPResource.GetString("InvalidObjectId", id));
			}
			ULS.SendTraceTag(6129875u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Constructing object of type '{0}'", array[i]);
			switch (array[i])
			{
			case "site":
			{
				Guid guid2 = new Guid(array[i + 1]);
				if (guid2 == SPContext.Current.Site.ID)
				{
					obj2 = SPContext.Current.Site;
					break;
				}
				SPSite sPSite4;
				try
				{
					sPSite4 = new SPSite(guid2);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6129876u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Error occured when creating the site object [Id = {0}, Error Message = {1}, Details = {2}]", guid2, ex.Message, ex.ToString());
					throw CreateInvalidObjectIdException(id);
				}
				if (!IsValidSite(sPSite4))
				{
					ULS.SendTraceTag(6129877u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Site with [Id = {0}] is not valid", guid2);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = sPSite4;
				break;
			}
			case "web":
			{
				Guid guid = new Guid(array[i + 1]);
				if (SPContext.Current.Web.ID == guid)
				{
					obj2 = SPContext.Current.Web;
					break;
				}
				SPWeb value = null;
				if (m_webCache.TryGetValue(guid, out value) && !value.IsClosed)
				{
					obj2 = value;
					break;
				}
				SPSite sPSite2 = null;
				if (obj != null)
				{
					sPSite2 = obj as SPSite;
				}
				if (sPSite2 == null)
				{
					sPSite2 = SPContext.Current.Site;
				}
				value = sPSite2.OpenWeb(guid);
				m_webCache[guid] = value;
				obj2 = value;
				break;
			}
			case "list":
			{
				Guid guid4 = new Guid(array[i + 1]);
				SPWeb sPWeb4 = null;
				if (guid4 == SPContext.Current.Web.UserInfoListId)
				{
					obj2 = SPContext.Current.Web.SiteUserInfoList;
					break;
				}
				StringBuilder stringBuilder = new StringBuilder();
				for (int j = 0; j <= i + 1; j++)
				{
					if (stringBuilder.Length > 0)
					{
						stringBuilder.Append(s_separator[0]);
					}
					stringBuilder.Append(array[j]);
				}
				if (!m_listCache.TryGetValue(stringBuilder.ToString(), out var value2))
				{
					if (!(obj is SPWeb sPWeb5))
					{
						throw CreateInvalidObjectIdException(id);
					}
					value2 = ((!(guid4 == sPWeb5.UserInfoListId)) ? sPWeb5.Lists.GetById(guid4) : sPWeb5.SiteUserInfoList);
					m_listCache[stringBuilder.ToString()] = value2;
				}
				obj2 = value2;
				break;
			}
			case "appinstance":
			{
				Guid appInstanceId = new Guid(array[i + 1]);
				SPWeb web4 = obj as SPWeb;
				SPAppInstance appInstance2 = SPAppCatalog.GetAppInstance(web4, appInstanceId);
				obj2 = appInstance2;
				break;
			}
			case "tenantappinstance":
			{
				Guid appInstance = new Guid(array[i + 1]);
				SPWeb web = obj as SPWeb;
				SPTenantAppInstance tenantAppInstance = TenantAppUtility.GetTenantAppInstance(web, appInstance);
				obj2 = tenantAppInstance;
				break;
			}
			case "appsourceinfo":
			{
				Guid sourceInfoId = new Guid(array[i + 1]);
				SPWeb web3 = obj as SPWeb;
				SPApp appBySourceInfoId = SPAppCatalog.GetAppBySourceInfoId(web3, sourceInfoId);
				obj2 = appBySourceInfoId;
				break;
			}
			case "field":
			{
				Guid guid7 = new Guid(array[i + 1]);
				if (obj is SPList)
				{
					SPList sPList2 = (SPList)obj;
					obj2 = sPList2.Fields[guid7];
					break;
				}
				SPWeb sPWeb8 = (SPWeb)obj;
				SPField sPField = sPWeb8.Fields.GetFieldById(guid7, bThrowException: false);
				if (sPField == null)
				{
					sPField = sPWeb8.AvailableFields[guid7];
				}
				obj2 = sPField;
				break;
			}
			case "item":
			{
				SPList sPList6 = (SPList)obj;
				string[] array2 = array[i + 1].Split(s_listItemSubSeparator, StringSplitOptions.RemoveEmptyEntries);
				if ((sPList6.HasExternalDataSource && array2.Length == 0) || (!sPList6.HasExternalDataSource && array2.Length < 2))
				{
					ULS.SendTraceTag(6129878u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "List with [Id = {0}] has an external data source and invalid data exists for the list '{1}'", sPList6.ID, array[i + 1]);
					throw CreateInvalidObjectIdException(id);
				}
				int num4 = -1;
				try
				{
					if (sPList6.HasExternalDataSource)
					{
						obj2 = sPList6.GetItemByStringId_Client(array2[0]);
						break;
					}
					num4 = int.Parse(array2[0], CultureInfo.InvariantCulture);
					bool bDatesInUtc = array2[1] == "1";
					obj2 = sPList6.GetItemById_Client(num4, bDatesInUtc);
				}
				catch (ArgumentException ex2)
				{
					ULS.SendTraceTag(6129879u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Cannot get the listitem with [Id = {0}]", num4);
					throw new SPException(ex2.Message, -2130575338);
				}
				break;
			}
			case "view":
			{
				SPList sPList5 = (SPList)obj;
				Guid viewGuid = new Guid(array[i + 1]);
				obj2 = sPList5.GetView(viewGuid);
				break;
			}
			case "form":
			{
				SPList sPList7 = (SPList)obj;
				Guid guid10 = new Guid(array[i + 1]);
				obj2 = null;
				foreach (SPForm form in sPList7.Forms)
				{
					if (form.ID == guid10)
					{
						obj2 = form;
						break;
					}
				}
				break;
			}
			case "feature":
			{
				Guid guid3 = new Guid(array[i + 1]);
				if (obj is SPSite)
				{
					SPSite sPSite5 = (SPSite)obj;
					obj2 = sPSite5.Features[guid3];
					break;
				}
				if (obj is SPWeb)
				{
					SPWeb sPWeb2 = (SPWeb)obj;
					obj2 = sPWeb2.Features[guid3];
					break;
				}
				ULS.SendTraceTag(6129880u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for feature [Id = {0}] is not a site or web", guid3);
				throw CreateInvalidObjectIdException(id);
			}
			case "eventreceiver":
			{
				Guid guid9 = new Guid(array[i + 1]);
				if (obj is SPSite)
				{
					SPSite sPSite8 = (SPSite)obj;
					obj2 = sPSite8.EventReceivers[guid9];
					break;
				}
				if (obj is SPWeb)
				{
					SPWeb sPWeb10 = (SPWeb)obj;
					obj2 = sPWeb10.EventReceivers[guid9];
					break;
				}
				if (obj is SPList)
				{
					SPList sPList4 = (SPList)obj;
					obj2 = sPList4.EventReceivers[guid9];
					break;
				}
				ULS.SendTraceTag(6129881u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for event [Id = {0}] is not a site, web or list", guid9);
				throw CreateInvalidObjectIdException(id);
			}
			case "folder":
			{
				Guid guid6 = new Guid(array[i + 1]);
				if (!(obj is SPWeb sPWeb7))
				{
					ULS.SendTraceTag(6129882u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for folder [Id = {0}] is not a web", guid6);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = sPWeb7.GetFolder(guid6);
				break;
			}
			case "file":
			{
				string text3 = array[i + 1];
				if (!(obj is SPWeb sPWeb6))
				{
					ULS.SendTraceTag(6129883u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for file [Url = {0}] is not a web", text3);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = sPWeb6.GetFile(text3);
				break;
			}
			case "contenttype":
			{
				string text8 = array[i + 1];
				if (obj is SPWeb)
				{
					SPWeb sPWeb14 = (SPWeb)obj;
					obj2 = sPWeb14.ContentTypes.GetById(text8);
					break;
				}
				if (obj is SPList)
				{
					SPList sPList8 = (SPList)obj;
					obj2 = sPList8.ContentTypes.GetById(text8);
					break;
				}
				ULS.SendTraceTag(6129884u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for contentType [Id = {0}] is not a web or list", text8);
				throw CreateInvalidObjectIdException(id);
			}
			case "u":
			{
				string s2 = array[i + 1];
				int num3 = int.Parse(s2, CultureInfo.InvariantCulture);
				if (!(obj is SPSite sPSite6))
				{
					ULS.SendTraceTag(6129885u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent site object is null");
					throw CreateInvalidObjectIdException(id);
				}
				if (!IsValidSite(sPSite6))
				{
					ULS.SendTraceTag(6129886u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Site [Id = {0}] is not valid", sPSite6.ID);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = ((!(sPSite6.ID == SPContext.Current.Site.ID)) ? sPSite6.RootWeb.SiteUsers.GetByID(num3) : ((num3 != SPContext.Current.Web.CurrentUser.ID) ? SPContext.Current.Web.SiteUsers.GetByID(num3) : SPContext.Current.Web.CurrentUser));
				break;
			}
			case "g":
			{
				string s = array[i + 1];
				int id2 = int.Parse(s, CultureInfo.InvariantCulture);
				if (!(obj is SPSite sPSite))
				{
					ULS.SendTraceTag(6129887u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent site object is null");
					throw CreateInvalidObjectIdException(id);
				}
				if (!IsValidSite(sPSite))
				{
					ULS.SendTraceTag(6129888u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Site [Id = {0}] is not valid", sPSite.ID);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = ((!(sPSite.ID == SPContext.Current.Site.ID)) ? sPSite.RootWeb.SiteGroups.GetByID(id2) : SPContext.Current.Web.SiteGroups.GetByID(id2));
				break;
			}
			case "ra":
			{
				if (!(obj is SPSecurableObject sPSecurableObject))
				{
					ULS.SendTraceTag(6129889u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object is not SPSecurableObject object");
					throw CreateInvalidObjectIdException(id);
				}
				string s3 = array[i + 1];
				int principalId = int.Parse(s3, CultureInfo.InvariantCulture);
				obj2 = sPSecurableObject.RoleAssignments.GetByPrincipalId(principalId);
				break;
			}
			case "rd":
			{
				string text5 = array[i + 1];
				int id3 = int.Parse(text5, CultureInfo.InvariantCulture);
				if (!(obj is SPWeb sPWeb11))
				{
					ULS.SendTraceTag(6129890u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for RoleDefinition [Id = {0}] is not a web", text5);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = sPWeb11.RoleDefinitions.GetById(id3);
				break;
			}
			case "wpd":
			{
				string text4 = array[i + 1];
				ParseWebPartDefId(text4, out var scope, out var webPartId);
				if (!(obj is SPFile sPFile2))
				{
					ULS.SendTraceTag(6129891u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for WebPartDefinition [Id = {0}] is not a SPFile object", text4);
					throw CreateInvalidObjectIdException(id);
				}
				SPLimitedWebPartManager limitedWebPartManager = sPFile2.GetLimitedWebPartManager(scope);
				System.Web.UI.WebControls.WebParts.WebPart webPart = limitedWebPartManager.WebParts[webPartId];
				obj2 = new SPWebPartDefinition(webPartId, webPart, limitedWebPartManager);
				break;
			}
			case "wfa":
			{
				string text2 = array[i + 1];
				Guid associationId = new Guid(text2);
				if (obj is SPWeb)
				{
					SPWeb sPWeb3 = (SPWeb)obj;
					obj2 = sPWeb3.WorkflowAssociations[associationId];
					break;
				}
				if (obj is SPList)
				{
					SPList sPList = (SPList)obj;
					obj2 = sPList.WorkflowAssociations[associationId];
					break;
				}
				if (obj is SPContentType)
				{
					SPContentType sPContentType = (SPContentType)obj;
					obj2 = sPContentType.WorkflowAssociations[associationId];
					break;
				}
				ULS.SendTraceTag(6131712u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for WorkflowAssociation [Id = {0}] is not a web, list or contentType", text2);
				throw CreateInvalidObjectIdException(id);
			}
			case "wft":
			{
				string text = array[i + 1];
				Guid templateId = new Guid(text);
				if (!(obj is SPWeb sPWeb))
				{
					ULS.SendTraceTag(6131713u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for WorkflowTemplate [Id = {0}] is not a web", text);
					throw CreateInvalidObjectIdException(id);
				}
				obj2 = sPWeb.WorkflowTemplates[templateId];
				break;
			}
			case "recyclebinitem":
			{
				string text7 = array[i + 1];
				Guid id5 = new Guid(text7);
				if (obj is SPSite)
				{
					SPSite sPSite9 = (SPSite)obj;
					obj2 = sPSite9.RecycleBin.GetItemById(id5);
					break;
				}
				if (obj is SPWeb)
				{
					SPWeb sPWeb13 = (SPWeb)obj;
					obj2 = sPWeb13.RecycleBin.GetItemById(id5);
					break;
				}
				ULS.SendTraceTag(6131714u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for RecycleBinItem [Id = {0}] is not a site or web", text7);
				throw CreateInvalidObjectIdException(id);
			}
			case "navnode":
			{
				string text6 = array[i + 1];
				if (!(obj is SPWeb sPWeb12))
				{
					ULS.SendTraceTag(6131715u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for NavigationNode [Id = {0}] is not a web", text6);
					throw CreateInvalidObjectIdException(id);
				}
				int id4 = int.Parse(text6, CultureInfo.InvariantCulture);
				obj2 = sPWeb12.Navigation.GetNodeById(id4);
				break;
			}
			case "usercustomaction":
			{
				Guid guid8 = new Guid(array[i + 1]);
				if (obj is SPSite)
				{
					SPSite sPSite7 = (SPSite)obj;
					obj2 = sPSite7.UserCustomActions[guid8];
					break;
				}
				if (obj is SPWeb)
				{
					SPWeb sPWeb9 = (SPWeb)obj;
					obj2 = sPWeb9.UserCustomActions[guid8];
					break;
				}
				if (obj is SPList)
				{
					SPList sPList3 = (SPList)obj;
					obj2 = sPList3.UserCustomActions[guid8];
					break;
				}
				ULS.SendTraceTag(6131716u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for UserCustomAction [Id = {0}] is not a site, web or list", guid8);
				throw CreateInvalidObjectIdException(id);
			}
			case "fl":
			{
				Guid guid5 = new Guid(array[i + 1]);
				if (obj is SPContentType)
				{
					SPContentType sPContentType2 = (SPContentType)obj;
					obj2 = sPContentType2.FieldLinks[guid5];
					break;
				}
				ULS.SendTraceTag(6131717u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for FieldLink [Id = {0}] is not a contentType", guid5);
				throw CreateInvalidObjectIdException(id);
			}
			case "fi":
			{
				int num2 = int.Parse(array[i + 1], CultureInfo.InvariantCulture);
				if (obj is SPFile)
				{
					SPFile sPFile = (SPFile)obj;
					obj2 = sPFile.Versions.GetVersionFromID(num2);
					break;
				}
				ULS.SendTraceTag(6131718u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for FileVersion [Id = {0}] is not a SPFile", num2);
				throw CreateInvalidObjectIdException(id);
			}
			case "pns":
				if (obj is SPWeb)
				{
					SPWeb web2 = (SPWeb)obj;
					SPPushNotificationSubscriberProvider sPPushNotificationSubscriberProvider = new SPPushNotificationSubscriberProvider(web2);
					if (int.TryParse(array[i + 1], out var result))
					{
						obj2 = sPPushNotificationSubscriberProvider.ReadSubscriber(result);
					}
					break;
				}
				ULS.SendTraceTag(6131719u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for PushNotificationSubscriber is not a web");
				throw CreateInvalidObjectIdException(id);
			case "at":
				if (obj is SPListItem sPListItem)
				{
					obj2 = sPListItem.Attachments_Client.GetByFileName(array[i + 1]);
					break;
				}
				ULS.SendTraceTag(6131720u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Parent object for Attachment is not a SPListItem");
				throw CreateInvalidObjectIdException(id);
			case "extappp":
			{
				SPAppPrincipalManager manager2 = SPAppPrincipalManager.GetManager(SPServiceContext.Current);
				obj2 = manager2.LookupAppPrincipal(SPAppPrincipalIdentityProvider.External, SPAppPrincipalName.CreateFromNameIdentifier(array[i + 1]));
				break;
			}
			case "intapp":
			{
				SPAppPrincipalManager manager = SPAppPrincipalManager.GetManager(SPServiceContext.Current);
				obj2 = manager.LookupAppPrincipal(SPAppPrincipalIdentityProvider.Internal, SPAppPrincipalName.CreateFromNameIdentifier(array[i + 1]));
				break;
			}
			case "audit":
				if (obj is SPSite)
				{
					SPSite sPSite3 = obj as SPSite;
					obj2 = sPSite3.Audit;
					break;
				}
				ULS.SendTraceTag(6640995u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Invalid audit identity '{0}'", id);
				throw CreateInvalidObjectIdException(id);
			case "timezone":
			{
				int num = int.Parse(array[i + 1], CultureInfo.InvariantCulture);
				foreach (SPTimeZone globalTimeZone in SPRegionalSettings.GlobalTimeZones)
				{
					if (globalTimeZone.Id == num)
					{
						obj2 = globalTimeZone;
					}
				}
				if (obj2 == null)
				{
					ULS.SendTraceTag(7608090u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Unable to find this timezone id in SPRegionalSettings.GlobalTimeZones. '{0}'", id);
					throw CreateInvalidObjectIdException(id);
				}
				break;
			}
			default:
				ULS.SendTraceTag(6131721u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Invalid object type '{0}'", array[i]);
				throw CreateInvalidObjectIdException(id);
			}
			obj = obj2;
		}
		return obj2;
	}

	private static ArgumentException CreateInvalidObjectIdException(string id)
	{
		ULS.SendTraceTag(846083190u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "The object identity '{0}' is not valid.", id);
		return new ArgumentException(SPResource.GetString("InvalidObjectId", id));
	}

	private static string CombineId(params string[] parts)
	{
		return AppendId(string.Empty, parts);
	}

	private static string AppendId(string id, params string[] parts)
	{
		StringBuilder stringBuilder = new StringBuilder(id);
		for (int i = 0; i < parts.Length; i++)
		{
			if (string.IsNullOrEmpty(parts[i]))
			{
				throw new ArgumentException();
			}
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(s_separator[0]);
			}
			stringBuilder.Append(parts[i]);
		}
		if (stringBuilder.Length == 0)
		{
			throw new ArgumentException();
		}
		return stringBuilder.ToString();
	}

	internal static string GetSiteCanonicalId(SPSite site)
	{
		return CombineId("site", site.ID.ToString("D"));
	}

	internal static string GetAuditForSiteCanonicalId(SPSite site)
	{
		return CombineId("site", site.ID.ToString("D"), "audit", "0");
	}

	internal static string GetTimeZoneCanonicalId(SPTimeZone timeZone)
	{
		return CombineId("timezone", timeZone.Id.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetWebCanonicalId(SPWeb web)
	{
		return CombineId("site", web.Site.ID.ToString("D"), "web", web.ID.ToString("D"));
	}

	internal static string GetListCanonicalId(SPList list)
	{
		if (list.IsUserInformationList)
		{
			return GetListCanonicalId(list.ID, list.Lists.Web.ID, list.Lists.Web.Site.ID);
		}
		return GetListCanonicalId(list.ID, list.ParentWeb.ID, list.ParentWeb.Site.ID);
	}

	private static string GetListCanonicalId(Guid listId, Guid webId, Guid siteId)
	{
		return CombineId("site", siteId.ToString("D"), "web", webId.ToString("D"), "list", listId.ToString("D"));
	}

	internal static string GetAppInstanceCanonicalId(Guid appInstanceId, Guid inWebId, Guid inSiteId)
	{
		return CombineId("site", inSiteId.ToString("D"), "web", inWebId.ToString("D"), "appinstance", appInstanceId.ToString("D"));
	}

	internal static string GetTenantAppInstanceCanonicalId(Guid appInstanceId, Guid webId, Guid siteId)
	{
		return CombineId("site", siteId.ToString("D"), "web", webId.ToString("D"), "tenantappinstance", appInstanceId.ToString("D"));
	}

	internal static string GetAppCanonicalId(Guid appSourceInfoId, Guid inSiteId)
	{
		return CombineId("site", inSiteId.ToString("D"), "appsourceinfo", appSourceInfoId.ToString("D"));
	}

	internal static string GetViewCanonicalId(SPView view)
	{
		string listCanonicalId = GetListCanonicalId(view.ParentList);
		return AppendId(listCanonicalId, "view", view.ID.ToString("D"));
	}

	internal static string GetListItemCanonicalId(SPListItem item)
	{
		string listCanonicalId = GetListCanonicalId(item.ParentList);
		if (item.ParentList.HasExternalDataSource)
		{
			return AppendId(listCanonicalId, "item", (string)item["BdcIdentity"]);
		}
		return AppendId(listCanonicalId, "item", item.ID.ToString(CultureInfo.InvariantCulture) + "," + (item.ListItems.QueryInternal.DatesInUtc ? "1" : "0"));
	}

	internal static string GetFeatureCanonicalId(SPFeature feature, SPFeatureScope scope, object parent)
	{
		switch (scope)
		{
		case SPFeatureScope.Web:
		{
			SPWeb web = (SPWeb)parent;
			return AppendId(GetWebCanonicalId(web), "feature", feature.DefinitionId.ToString("D"));
		}
		case SPFeatureScope.Site:
		{
			SPSite sPSite = (SPSite)parent;
			if (!IsValidSite(sPSite))
			{
				throw new ArgumentException();
			}
			return CombineId("site", sPSite.ID.ToString("D"), "feature", feature.DefinitionId.ToString("D"));
		}
		default:
			throw new ArgumentException();
		}
	}

	internal static string GetEventReceiverCanonicalId(SPEventReceiverDefinition eventReceiver, SPEventHostType hostType, object host)
	{
		string text = null;
		return hostType switch
		{
			SPEventHostType.Site => AppendId(GetSiteCanonicalId((SPSite)host), "eventreceiver", eventReceiver.Id.ToString()), 
			SPEventHostType.Web => AppendId(GetWebCanonicalId((SPWeb)host), "eventreceiver", eventReceiver.Id.ToString()), 
			SPEventHostType.List => AppendId(GetListCanonicalId((SPList)host), "eventreceiver", eventReceiver.Id.ToString()), 
			_ => throw SPUtility.GetStandardArgumentException("hostType"), 
		};
	}

	internal static string GetFormCanonicalId(SPForm form)
	{
		return AppendId(GetListCanonicalId(form.ParentList), "form", form.ID.ToString("D"));
	}

	internal static string GetFolderCanonicalId(SPFolder folder)
	{
		return AppendId(GetWebCanonicalId(folder.ParentWeb), "folder", folder.UniqueId.ToString("D"));
	}

	internal static string GetFieldCanonicalId(SPField field)
	{
		SPFieldCollection fields = field.Fields;
		if (fields.List != null)
		{
			return AppendId(GetListCanonicalId(fields.List), "field", field.Id.ToString("D"));
		}
		return AppendId(GetWebCanonicalId(fields.Web), "field", field.Id.ToString("D"));
	}

	internal static string GetRelatedFieldCanonicalId(SPRelatedField relatedField)
	{
		return AppendId(GetListCanonicalId(relatedField.ListId, relatedField.WebId, relatedField.LookupList.ParentWeb.Site.ID), "field", relatedField.FieldId.ToString("D"));
	}

	internal static string GetRelatedFieldDataCanonicalId(SPRelatedFieldExtendedData relatedFieldExtendedData)
	{
		return AppendId(GetListCanonicalId(relatedFieldExtendedData.ListId, relatedFieldExtendedData.WebId, relatedFieldExtendedData.SiteId), "field", relatedFieldExtendedData.FieldId.ToString("D"));
	}

	internal static string GetContentTypeCanonicalId(SPContentType contentType)
	{
		if (contentType.List == null)
		{
			return AppendId(GetWebCanonicalId(contentType.Web), "contenttype", contentType.Id.ToString());
		}
		return AppendId(GetListCanonicalId(contentType.List), "contenttype", contentType.Id.ToString());
	}

	internal static string GetFileCanonicalId(SPFile file)
	{
		return AppendId(GetWebCanonicalId(file.Web), "file", file.ServerRelativeUrl);
	}

	internal static string GetUserCanonicalId(SPUser user)
	{
		return CombineId("site", user.SiteId.ToString("D"), "u", user.ID.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetGroupCanonicalId(SPGroup group)
	{
		return CombineId("site", group.ParentWeb.Site.ID.ToString("D"), "g", group.ID.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetRoleDefinitionCanonicalId(SPRoleDefinition role)
	{
		return AppendId(GetWebCanonicalId(role.ParentWeb), "rd", role.Id.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetRoleAssignmentCanonicalId(SPRoleAssignment role)
	{
		SPSecurableObject parentSecurableObject = role.ParentSecurableObject;
		string id = null;
		if (parentSecurableObject is SPWeb)
		{
			id = GetWebCanonicalId((SPWeb)parentSecurableObject);
		}
		else if (parentSecurableObject is SPList)
		{
			id = GetListCanonicalId((SPList)parentSecurableObject);
		}
		else if (parentSecurableObject is SPListItem)
		{
			id = GetListItemCanonicalId((SPListItem)parentSecurableObject);
		}
		return AppendId(id, "ra", role.Member.ID.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetUserCustomActionCanonicalId(SPUserCustomAction userCustomAction, SPUserCustomActionScope scope, object parent)
	{
		switch (scope)
		{
		case SPUserCustomActionScope.Site:
		{
			SPSite sPSite = (SPSite)parent;
			return CombineId("site", sPSite.ID.ToString("D"), "usercustomaction", userCustomAction.Id.ToString("D"));
		}
		case SPUserCustomActionScope.Web:
		{
			SPWeb web = (SPWeb)parent;
			return AppendId(GetWebCanonicalId(web), "usercustomaction", userCustomAction.Id.ToString("D"));
		}
		case SPUserCustomActionScope.List:
		{
			SPList list = (SPList)parent;
			return AppendId(GetListCanonicalId(list), "usercustomaction", userCustomAction.Id.ToString("D"));
		}
		default:
			throw new ArgumentException();
		}
	}

	internal static string GetPushNotificationSubscriberCanonicalId(SPPushNotificationSubscriber subscriber)
	{
		string webCanonicalId = GetWebCanonicalId(subscriber.ParentWeb);
		return AppendId(webCanonicalId, "pns", subscriber.StoreItemId.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetWebPartDefinitionCanonicalId(SPWebPartDefinition webPart)
	{
		SPLimitedWebPartManager limitedWebPartManager = webPart.LimitedWebPartManager;
		string text = ((int)limitedWebPartManager.Scope).ToString(CultureInfo.InvariantCulture) + ',' + webPart.Id.ToString("D");
		return AppendId(GetWebCanonicalId(limitedWebPartManager.Web), "file", limitedWebPartManager.ServerRelativeUrl, "wpd", text);
	}

	private static void ParseWebPartDefId(string strId, out PersonalizationScope scope, out Guid webPartId)
	{
		int num = strId.IndexOf(',');
		if (num <= 0 || num >= strId.Length - 1)
		{
			throw CreateInvalidObjectIdException(strId);
		}
		string s = strId.Substring(0, num);
		string g = strId.Substring(num + 1);
		int num2 = int.Parse(s, CultureInfo.InvariantCulture);
		scope = (PersonalizationScope)num2;
		webPartId = new Guid(g);
	}

	internal static string GetWorkflowTemplateCanonicalId(SPWorkflowTemplate template)
	{
		SPWeb parentWeb = template.ParentCollection.ParentWeb;
		return AppendId(GetWebCanonicalId(parentWeb), "wft", template.Id.ToString("D"));
	}

	internal static string GetWorkflowAssociationCanonicalId(SPWorkflowAssociation workflowAssociation)
	{
		string result = null;
		switch (workflowAssociation.ParentCollection.CollectionType)
		{
		case SPWorkflowAssociationCollectionType.ContentType:
		{
			SPContentType parentContentType = ((SPContentTypeWorkflowAssociationCollection)workflowAssociation.ParentCollection).ParentContentType;
			result = AppendId(GetContentTypeCanonicalId(parentContentType), "wfa", workflowAssociation.Id.ToString("D"));
			break;
		}
		case SPWorkflowAssociationCollectionType.List:
		{
			SPList parentList = workflowAssociation.ParentCollection.ParentList;
			result = AppendId(GetListCanonicalId(parentList), "wfa", workflowAssociation.Id.ToString("D"));
			break;
		}
		case SPWorkflowAssociationCollectionType.Web:
		{
			SPWeb parentWeb = workflowAssociation.ParentCollection.ParentWeb;
			result = AppendId(GetWebCanonicalId(parentWeb), "wfa", workflowAssociation.Id.ToString("D"));
			break;
		}
		}
		return result;
	}

	internal static string GetRecycleBinItemCanonicalId(SPRecycleBinItemCollection collection, SPRecycleBinItem item)
	{
		string text = null;
		if (collection.Web == null)
		{
			return CombineId("site", collection.Site.ID.ToString("D"), "recyclebinitem", item.ID.ToString("D"));
		}
		return AppendId(GetWebCanonicalId(collection.Web), "recyclebinitem", item.ID.ToString("D"));
	}

	internal static string GetNavigationNodeCanonicalId(SPNavigationNode node)
	{
		return AppendId(GetWebCanonicalId(node.Navigation.Web), "navnode", node.Id.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetFieldLinkCanonicalId(SPFieldLink fieldLink)
	{
		return AppendId(GetContentTypeCanonicalId(fieldLink.Parent.Parent), "fl", fieldLink.Id.ToString("D"));
	}

	internal static string GetFileVersionCanonicalId(SPFileVersion fileVersion)
	{
		return AppendId(GetFileCanonicalId(fileVersion.File), "fi", fileVersion.ID.ToString(CultureInfo.InvariantCulture));
	}

	internal static string GetCanonicalId(SPAttachment_Client attachment)
	{
		return AppendId(GetListItemCanonicalId(attachment.Item), "at", attachment.FileName);
	}

	internal static string GetCanonicalId(SPAppPrincipal appPrincipal)
	{
		if (appPrincipal.IdentityProvider.IdentityProviderType == SPAppPrincipalIdentityProviderType.External)
		{
			return CombineId("extappp", appPrincipal.NameIdentifier);
		}
		return CombineId("intapp", appPrincipal.NameIdentifier);
	}
}
