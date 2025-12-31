using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Design;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class FeatureHandler : SPFeatureReceiver
{
	internal enum CAMLBooleanOperator
	{
		AND,
		OR
	}

	private const string UpgradeActionConfigureMasterPageGalleryViewsAndDefaultContentType = "ConfigureMasterPageGalleryViewsAndDefaultContentType";

	private const string BackupDeleteHtmlMasterPages = "BackupDeleteHtmlMasterPages";

	private const string RemoveHtmlFilesIfAssociatedFileGhosted = "RemoveHtmlFilesIfAssociatedFileGhosted";

	private const string RemoveFilesActionName = "RemoveFiles";

	private SPLog upgradeLog;

	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		CommonUtilities.ConfirmNotNull(receiverProperties.Definition, "receiverProperties.Definition");
		ULS.SendTraceTag(1835625524u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Html Design feature activating.");
		if (receiverProperties.Definition.Scope == SPFeatureScope.Site)
		{
			SPSite sPSite = (SPSite)receiverProperties.Feature.Parent;
			CommonUtilities.ConfirmNotNull(sPSite, "receiverProperties.Feature.Parent");
			SPList catalog = sPSite.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
			HtmlDesignEventReceiver.Register(sPSite.RootWeb);
			CreateMasterPageGalleryViews(catalog, sPSite.RootWeb);
			SetMasterPageGalleryDefaultContentType(catalog);
			CreateAssetPickerDialogView(sPSite.RootWeb);
			AssociateAndConvertOOBPagesIfNotModified(sPSite.RootWeb, catalog);
		}
		ULS.SendTraceTag(1835625525u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Html Design feature activation event handled successfully.");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		CommonUtilities.ConfirmNotNull(receiverProperties.Definition, "receiverProperties.Definition");
		ULS.SendTraceTag(1835625526u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Html Design feature deactivating.");
		if (receiverProperties.Definition.Scope == SPFeatureScope.Site)
		{
			SPSite sPSite = (SPSite)receiverProperties.Feature.Parent;
			CommonUtilities.ConfirmNotNull(sPSite, "receiverProperties.Feature.Parent");
			HtmlDesignEventReceiver.UnRegister(sPSite.RootWeb);
		}
		ULS.SendTraceTag(1835625527u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Html Design feature deactivation event handled successfully.");
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	internal static void CreateAssetPickerDialogView(SPWeb web)
	{
		SPList catalog = web.GetCatalog(SPListTemplateType.MasterPageCatalog);
		SPField sPField = catalog.Fields[SPBuiltInFieldId.DocIcon];
		SPField sPField2 = catalog.Fields[SPBuiltInFieldId.LinkFilename];
		SPField sPField3 = catalog.Fields[SPBuiltInFieldId._ModerationStatus];
		StringCollection stringCollection = new StringCollection();
		stringCollection.Add(sPField.InternalName);
		stringCollection.Add(sPField2.InternalName);
		stringCollection.Add(sPField3.InternalName);
		string query = "<OrderBy><FieldRef Name=\"" + sPField2.InternalName + "\" /></OrderBy><Where><Or><And><Or>" + GetCAMLQueryExpressionToIncludeATextFieldValue("File_x0020_Type", "htm") + GetCAMLQueryExpressionToIncludeATextFieldValue("File_x0020_Type", "html") + "</Or>" + GetCAMLQueryExpressionToIncludeContentType(ContentTypeId.DesignFile) + "</And>" + GetCAMLQueryExpressionToIncludeContentType(WssContentTypeId.Folder) + "</Or></Where>";
		AddViewIfNotExists(catalog, web, "HtmlDesignViewNameHtmlDesignFiles", stringCollection, query, showFolders: true);
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(upgradeActionName, "upgradeActionName");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		if (!(properties.Feature.Parent is SPSite { RootWeb: var rootWeb } sPSite))
		{
			return;
		}
		upgradeLog = SPLog.GetInstance(typeof(PublishingFeatureHandler));
		switch (upgradeActionName)
		{
		case "ConfigureMasterPageGalleryViewsAndDefaultContentType":
			CommonUtilities.RunWithElevatedSiteAndWebEx(sPSite, rootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool refreshSite)
			{
				SPList catalog = elevatedWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
				AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists(catalog);
				CreateMasterPageGalleryViews(catalog, elevatedWeb);
				SetMasterPageGalleryDefaultContentType(catalog);
			});
			break;
		case "BackupDeleteHtmlMasterPages":
			CommonUtilities.RunWithElevatedSiteAndWebEx(sPSite, rootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool refreshSite)
			{
				LogForUpgrade("Begin: BackupDeleteHtmlMasterPages");
				List<UpgradeFileData> masterPageUpgradeFileList = DesignUtilities.GetMasterPageUpgradeFileList(elevatedWeb);
				DesignUtilities.DeleteDesignFilesIfTrue(masterPageUpgradeFileList, delegate(UpgradeFileData file)
				{
					LogForUpgrade(string.Format(CultureInfo.InvariantCulture, "Upgrading file {0} from web {1}", new object[2]
					{
						file.ServerRelativePath,
						file.web.Url
					}));
					file.BackUp();
					return true;
				});
				LogForUpgrade("End: BackupDeleteHtmlMasterPages");
			});
			break;
		case "RemoveHtmlFilesIfAssociatedFileGhosted":
			CommonUtilities.RunWithElevatedSiteAndWebEx(sPSite, rootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool refreshSite)
			{
				LogForUpgrade("Begin: RemoveHtmlFilesIfAssociatedFileGhosted");
				List<UpgradeFileData> upgradeFileList = DesignUtilities.GetUpgradeFileList(elevatedWeb, parameters);
				DesignUtilities.DeleteDesignFilesIfTrue(upgradeFileList, delegate(UpgradeFileData file)
				{
					if (file.IsNoneditableFileGhosted())
					{
						LogForUpgrade(string.Format(CultureInfo.InvariantCulture, "RemoveHtmlFilesIfAssociatedFileGhosted: File {0} from web {1} has ghosted associated file, need to upgrade.", new object[2]
						{
							file.ServerRelativePath,
							file.web.Url
						}));
						ULS.SendTraceTag(2451425u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RemoveHtmlFilesIfAssociatedFileGhosted: File {0} from web {1} has ghosted associated file, upgrading.", file.ServerRelativePath, file.web.Url);
						file.Disassociate();
						return true;
					}
					LogForUpgrade(string.Format(CultureInfo.InvariantCulture, "RemoveHtmlFilesIfAssociatedFileGhosted: File {0} from web {1} has unghosted associated file, do not upgrade.", new object[2]
					{
						file.ServerRelativePath,
						file.web.Url
					}));
					return false;
				});
				LogForUpgrade("End: RemoveHtmlFilesIfAssociatedFileGhosted");
			});
			break;
		case "RemoveFiles":
			CommonUtilities.RunWithElevatedSiteAndWebEx(sPSite, rootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool refreshSite)
			{
				LogForUpgrade("Begin: RemoveFilesActionName");
				List<UpgradeFileData> upgradeFileList = DesignUtilities.GetUpgradeFileList(elevatedWeb, parameters);
				DesignUtilities.DeleteDesignFilesIfTrue(upgradeFileList, delegate(UpgradeFileData file)
				{
					LogForUpgrade(string.Format(CultureInfo.InvariantCulture, "RemoveFilesActionName: File {0} from web {1} is going to be upgraded.", new object[2]
					{
						file.ServerRelativePath,
						file.web.Url
					}));
					ULS.SendTraceTag(2451426u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RemoveFilesActionName: File {0} from web {1} is going to be upgraded.", file.ServerRelativePath, file.web.Url);
					return true;
				});
				LogForUpgrade("End: RemoveFilesActionName");
			});
			break;
		}
	}

	private void LogForUpgrade(string message)
	{
		if (upgradeLog != null)
		{
			upgradeLog.Info(message);
		}
	}

	private static void AssociateAndConvertOOBPagesIfNotModified(SPWeb web, SPList masterPageGallery)
	{
		string[] array = new string[2] { "seattle.master", "oslo.master" };
		string[] array2 = array;
		foreach (string secondPart in array2)
		{
			string text = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, CommonUtilities.ConcatUrls("_catalogs/masterpage", secondPart));
			string text2 = text.Replace(".master", ".html");
			SPListItem fileAtUrlIfExist = DesignUtilities.GetFileAtUrlIfExist(web, text2);
			SPListItem fileAtUrlIfExist2 = DesignUtilities.GetFileAtUrlIfExist(web, text);
			if (fileAtUrlIfExist == null || fileAtUrlIfExist2 == null)
			{
				continue;
			}
			try
			{
				if (masterPageGallery.ForceCheckout)
				{
					fileAtUrlIfExist.File.CheckOut();
				}
				if (DesignUtilities.IsFileUnghosted(fileAtUrlIfExist2.File))
				{
					DesignUtilities.RemoveNoConversionEnabled(fileAtUrlIfExist);
				}
				else
				{
					DesignUtilities.SetNoConversionEnabled(fileAtUrlIfExist);
					fileAtUrlIfExist[FieldId.Associated] = true.ToString();
				}
				fileAtUrlIfExist.Update();
				if (masterPageGallery.ForceCheckout)
				{
					fileAtUrlIfExist.File.CheckIn(string.Empty);
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(2451427u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "AssociateAndConvertOOBPagesIfNotModified: Exception @ editable: '{0}', non editable '{1}' with message: '{2}'.", text2, text, ex);
			}
		}
	}

	internal void SetMasterPageGalleryDefaultContentType(SPList masterPageGallery)
	{
		LogForUpgrade("Begin: SetMasterPageGalleryDefaultContentType");
		if (masterPageGallery != null)
		{
			LogForUpgrade("SetMasterPageGalleryDefaultContentType: start setting default content type.");
			ULS.SendTraceTag(832351u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "SetMasterPageGalleryDefaultContentType: start setting default content type for web '{0}'.", masterPageGallery.ParentWeb.ServerRelativeUrl);
			CommonUtilities.SetDefaultContentType(masterPageGallery, ContentTypeId.DesignFile);
			LogForUpgrade("SetMasterPageGalleryDefaultContentType: end setting default content type.");
			ULS.SendTraceTag(832352u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "SetMasterPageGalleryDefaultContentType: end setting default content type for web '{0}'.", masterPageGallery.ParentWeb.ServerRelativeUrl);
		}
		else
		{
			LogForUpgrade("SetMasterPageGalleryDefaultContentType: master page gallery not found.");
			ULS.SendTraceTag(832353u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "SetMasterPageGalleryDefaultContentType: Master page gallery not found on web '{0}'.", masterPageGallery.ParentWeb.ServerRelativeUrl);
		}
		LogForUpgrade("End: SetMasterPageGalleryDefaultContentType");
	}

	private void AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists(SPList masterPageGallery)
	{
		LogForUpgrade("Begin: AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists");
		if (!masterPageGallery.Fields.Contains(FieldId.StatusAndPreview))
		{
			LogForUpgrade("AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists: 'StatusAndPreview' field is not found in the master page gallery. Adding...");
			SPField sPField = masterPageGallery.ParentWeb.Fields[FieldId.StatusAndPreview];
			if (sPField == null)
			{
				ULS.SendTraceTag(832354u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists: StatusAndPreview field not found on web '{0}'. Therefore, cannot add to the master page gallery.", masterPageGallery.ParentWeb.ServerRelativeUrl);
				LogForUpgrade("AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists: 'StatusAndPreview' field is not found in the web. Therefore, cannot add to the master page gallery.");
			}
			else
			{
				masterPageGallery.Fields.Add(sPField);
				masterPageGallery.Update();
				LogForUpgrade("AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists: 'StatusAndPreview' field successfully added to the master page gallery.");
			}
			LogForUpgrade("End: AddStatusAndPreviewFieldToMasterPageGalleryIfNotExists");
		}
	}

	internal void CreateMasterPageGalleryViews(SPList masterPageGallery, SPWeb web)
	{
		LogForUpgrade("Begin: CreateMasterPageGalleryViews");
		SPField sPField = masterPageGallery.Fields[SPBuiltInFieldId.DocIcon];
		SPField sPField2 = masterPageGallery.Fields[SPBuiltInFieldId.Title];
		SPField sPField3 = masterPageGallery.Fields[DisplayTemplateFieldId.TargetControlType];
		SPField sPField4 = masterPageGallery.Fields[DisplayTemplateFieldId.Hidden];
		SPField sPField5 = masterPageGallery.Fields[SPBuiltInFieldId.LinkFilename];
		SPField sPField6 = masterPageGallery.Fields[SPBuiltInFieldId.ContentType];
		SPField sPField7 = masterPageGallery.Fields[SPBuiltInFieldId._ModerationStatus];
		SPField sPField8 = masterPageGallery.Fields[FieldId.StatusAndPreview];
		SPField sPField9 = masterPageGallery.Fields[FieldId.AssociatedContentType];
		LogForUpgrade("CreateMasterPageGalleryViews: Related fields are fetched from the master page gallery.");
		StringCollection stringCollection = new StringCollection();
		stringCollection.Add(sPField.InternalName);
		stringCollection.Add(sPField5.InternalName);
		stringCollection.Add(sPField8.InternalName);
		stringCollection.Add(sPField6.InternalName);
		stringCollection.Add(sPField7.InternalName);
		string query = "<OrderBy><FieldRef Name=\"" + sPField5.InternalName + "\" /></OrderBy>" + GenerateCAMLWhereClause(new string[4]
		{
			GetCAMLQueryExpressionToExcludeContentType(ResourceFileType.Templates, "contenttype_devicechannelmappings_name"),
			GetCAMLQueryExpressionToExcludeContentType(ResourceFileType.Templates, "contenttype_masterpage_name"),
			GetCAMLQueryExpressionToExcludeContentType(ResourceFileType.Templates, "contenttype_pagelayout_name"),
			GetCAMLQueryExpressionToExcludeContentType(ResourceFileType.STSTemplate, "MasterPage")
		});
		AddViewIfNotExists(masterPageGallery, web, "HtmlDesignViewNameHtmlDesignsAndRelatedFiles", stringCollection, query, showFolders: true);
		LogForUpgrade("CreateMasterPageGalleryViews: HtmlDesignsAndRelatedFiles view successfully added the master page gallery.");
		stringCollection = new StringCollection();
		stringCollection.Add(sPField.InternalName);
		stringCollection.Add(sPField5.InternalName);
		stringCollection.Add(sPField8.InternalName);
		stringCollection.Add(sPField7.InternalName);
		query = "<OrderBy><FieldRef Name=\"" + sPField5.InternalName + "\" /></OrderBy>" + GenerateCAMLWhereClause(new string[1] { GetCAMLQueryExpressionToIncludeContentType(ContentTypeId.HtmlMasterPage) });
		AddViewIfNotExists(masterPageGallery, web, "HtmlDesignViewNameHtmlMasterPages", stringCollection, query, showFolders: false);
		LogForUpgrade("CreateMasterPageGalleryViews: HtmlMasterPages view successfully added the master page gallery.");
		stringCollection = new StringCollection();
		stringCollection.Add(sPField.InternalName);
		stringCollection.Add(sPField5.InternalName);
		stringCollection.Add(sPField8.InternalName);
		stringCollection.Add(sPField9.InternalName);
		stringCollection.Add(sPField7.InternalName);
		query = "<OrderBy><FieldRef Name=\"" + sPField9.InternalName + "\" /><FieldRef Name=\"" + sPField5.InternalName + "\" /></OrderBy>" + GenerateCAMLWhereClause(new string[1] { GetCAMLQueryExpressionToIncludeContentType(ContentTypeId.HtmlPageLayout) });
		AddViewIfNotExists(masterPageGallery, web, "HtmlDesignViewNameHtmlPageLayouts", stringCollection, query, showFolders: false);
		LogForUpgrade("CreateMasterPageGalleryViews: HtmlPageLayouts view successfully added the master page gallery.");
		stringCollection = new StringCollection();
		stringCollection.Add(sPField.InternalName);
		stringCollection.Add(sPField2.InternalName);
		stringCollection.Add(sPField5.InternalName);
		stringCollection.Add(sPField8.InternalName);
		stringCollection.Add(sPField6.InternalName);
		stringCollection.Add(sPField3.InternalName);
		stringCollection.Add(sPField4.InternalName);
		stringCollection.Add(sPField7.InternalName);
		query = "<OrderBy><FieldRef Name=\"" + sPField6.InternalName + "\" /><FieldRef Name=\"" + sPField5.InternalName + "\" /></OrderBy><Where>" + GetCAMLQueryExpressionToIncludeContentType(DisplayTemplateContentTypeId.DisplayBase) + "</Where>";
		AddViewIfNotExists(masterPageGallery, web, "HtmlDesignViewNameDesignTemplates", stringCollection, query, showFolders: false);
		LogForUpgrade("CreateMasterPageGalleryViews: DesignTemplates view successfully added the master page gallery.");
		LogForUpgrade("End: CreateMasterPageGalleryViews");
	}

	internal static void CreateDeviceChannelsView(SPWeb web, SPList deviceChannels)
	{
		SPField sPField = deviceChannels.Fields[FieldId.ChannelIsActive];
		SPField sPField2 = deviceChannels.Fields[FieldId.Title];
		SPField sPField3 = deviceChannels.Fields[FieldId.ChannelAlias];
		SPField sPField4 = deviceChannels.Fields[FieldId.ChannelDescription];
		StringCollection stringCollection = new StringCollection();
		stringCollection.Add(sPField.InternalName);
		stringCollection.Add(sPField2.InternalName);
		stringCollection.Add(sPField3.InternalName);
		stringCollection.Add(sPField4.InternalName);
		string query = "<OrderBy><FieldRef Name=\"ChannelPriority\" Ascending=\"false\"></FieldRef><FieldRef Name=\"Created\" Ascending=\"true\"></FieldRef></OrderBy>";
		AddViewIfNotExists(deviceChannels, web, "HtmlDesignViewNameAllDeviceChannelsSimpleListing", stringCollection, query, showFolders: true);
	}

	internal static string GetCAMLQueryExpressionToExcludeContentType(ResourceFileType resourceFileType, string contentTypeNameResourceToken)
	{
		return string.Format(CultureInfo.InvariantCulture, "<Neq><FieldRef Name='{0}'/><Value Type='Computed'>{1}</Value></Neq>", new object[2]
		{
			"ContentType",
			SPHttpUtility.HtmlEncode(Resources.GetString(resourceFileType, contentTypeNameResourceToken))
		});
	}

	internal static string GetCAMLQueryExpressionToIncludeContentType(SPContentTypeId contentTypeId)
	{
		return string.Format(CultureInfo.InvariantCulture, "<BeginsWith><FieldRef Name='{0}'/><Value Type='ContentTypeId'>{1}</Value></BeginsWith>", new object[2]
		{
			"ContentTypeId",
			contentTypeId.ToString()
		});
	}

	internal static string GetCAMLQueryExpressionToIncludeATextFieldValue(string fieldInternalName, string value)
	{
		return string.Format(CultureInfo.InvariantCulture, "<Eq><FieldRef Name='{0}' /><Value Type='Text'>{1}</Value></Eq>", new object[2] { fieldInternalName, value });
	}

	internal static void ConfigureToolbarAndXslLinkViewProperties(SPView view)
	{
		string viewXml = view.GetViewXml();
		XElement xElement;
		try
		{
			xElement = XElement.Parse(viewXml);
		}
		catch (XmlException ex)
		{
			ULS.SendTraceTag(832355u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "View xml parsing error on view '{0}': {1}", view.ID, ex.ToString());
			return;
		}
		XElement xElement2 = xElement.Element("Toolbar");
		if (xElement2 == null)
		{
			ULS.SendTraceTag(832384u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Toolbar node is not found in view xml of view '{0}'.", view.ID);
			return;
		}
		XAttribute xAttribute = xElement2.Attribute("Type");
		if (xAttribute == null)
		{
			ULS.SendTraceTag(832385u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Type attribute of Toolbar node is not found in view xml of view '{0}'.", view.ID);
			return;
		}
		xAttribute.Value = "None";
		string text = "XslLink";
		string text2 = "main.xsl";
		XElement xElement3 = xElement.Element(text);
		if (xElement3 != null)
		{
			xElement3.Value = text2;
		}
		else
		{
			xElement.Add(new XElement(text, text2));
		}
		view.SetViewXml(xElement.ToString());
	}

	private static void AddViewIfNotExists(SPList targetList, SPWeb web, string displayNameResourceToken, StringCollection viewFields, string query, bool showFolders, bool showCheckboxes = false)
	{
		bool flag = false;
		if (web.Properties[displayNameResourceToken] != null)
		{
			Guid guid = new Guid(web.Properties[displayNameResourceToken]);
			try
			{
				SPView sPView = targetList.Views[guid];
				if (sPView != null)
				{
					flag = true;
				}
			}
			catch (ArgumentException)
			{
			}
		}
		if (!flag)
		{
			uint iRowLimit = 0u;
			bool bPaged = true;
			bool bMakeViewDefault = false;
			SPView sPView2 = targetList.Views.Add("$Resources:cmscore," + displayNameResourceToken, viewFields, query, iRowLimit, bPaged, bMakeViewDefault);
			web.Properties[displayNameResourceToken] = sPView2.ID.ToString();
			web.Properties.Update();
			sPView2.TabularView = showCheckboxes;
			if (!showFolders)
			{
				sPView2.Scope = SPViewScope.Recursive;
			}
			ConfigureToolbarAndXslLinkViewProperties(sPView2);
			sPView2.Update();
		}
	}

	internal static string GenerateCAMLWhereClause(string[] booleanExpressions, CAMLBooleanOperator op = CAMLBooleanOperator.AND)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (booleanExpressions.Length == 0)
		{
			return stringBuilder.ToString();
		}
		stringBuilder.Append("<Where>");
		JoinCAMLBooleanExpressionsRecursive(stringBuilder, 0, booleanExpressions, op);
		stringBuilder.Append("</Where>");
		return stringBuilder.ToString();
	}

	private static void JoinCAMLBooleanExpressionsRecursive(StringBuilder sb, int idx, string[] booleanExpressions, CAMLBooleanOperator op)
	{
		if (idx == booleanExpressions.Length)
		{
			return;
		}
		checked
		{
			if (booleanExpressions.Length - idx > 1)
			{
				switch (op)
				{
				case CAMLBooleanOperator.AND:
					sb.Append("<And>");
					break;
				case CAMLBooleanOperator.OR:
					sb.Append("<Or>");
					break;
				}
			}
			sb.Append(booleanExpressions[idx]);
			JoinCAMLBooleanExpressionsRecursive(sb, idx + 1, booleanExpressions, op);
			if (booleanExpressions.Length - idx > 1)
			{
				switch (op)
				{
				case CAMLBooleanOperator.AND:
					sb.Append("</And>");
					break;
				case CAMLBooleanOperator.OR:
					sb.Append("</Or>");
					break;
				}
			}
		}
	}
}
