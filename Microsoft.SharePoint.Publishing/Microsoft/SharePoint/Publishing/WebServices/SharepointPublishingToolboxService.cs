using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web.Services;
using System.Web.Services.Protocols;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebServices;

/// <summary>Gets toolbox information for Microsoft SharePoint Designer 2010. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[WebService(Namespace = "http://schemas.microsoft.com/sharepoint/publishing/soap/", Name = "CMS Content Area Toolbox Info service", Description = "This web service is designed for FrontPage client to use")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public sealed class SharepointPublishingToolboxService : WebService
{
	private class TagInfo
	{
		public string name;

		public string assemblyName;

		public string namespaceName;

		public TagInfo(string name, string assemblyName, string namespaceName)
		{
			this.name = name;
			this.assemblyName = assemblyName;
			this.namespaceName = namespaceName;
		}
	}

	private class TagNameCreator
	{
		private const string CustomTagFormat = "CustomTag_{0}";

		private List<TagInfo> tagList;

		private static TagInfo[] builtInTags = new TagInfo[3]
		{
			new TagInfo("wss", typeof(FormField).Assembly.FullName, typeof(FormField).Namespace),
			new TagInfo("cmsf", typeof(BaseRichFieldType).Assembly.FullName, typeof(BaseRichFieldType).Namespace),
			new TagInfo("cmsc", typeof(BaseRichField).Assembly.FullName, typeof(BaseRichField).Namespace)
		};

		public TagInfo GetTag(Type type)
		{
			TagInfo tagInfo = FindTag(type, builtInTags);
			if (tagInfo == null)
			{
				tagInfo = FindTag(type, tagList);
			}
			if (tagInfo == null)
			{
				return CreateNewTag(type);
			}
			return tagInfo;
		}

		private static TagInfo FindTag(Type type, IEnumerable enumerable)
		{
			if (enumerable != null)
			{
				foreach (TagInfo item in enumerable)
				{
					if (string.Equals(type.Assembly.FullName, item.assemblyName, StringComparison.Ordinal) && string.Equals(type.Namespace, item.namespaceName, StringComparison.Ordinal))
					{
						return item;
					}
				}
			}
			return null;
		}

		private TagInfo CreateNewTag(Type type)
		{
			if (tagList == null)
			{
				tagList = new List<TagInfo>();
			}
			string name = string.Format(CultureInfo.InvariantCulture, "CustomTag_{0}", new object[1] { tagList.Count });
			TagInfo tagInfo = new TagInfo(name, type.Assembly.FullName, type.Namespace);
			tagList.Add(tagInfo);
			return tagInfo;
		}
	}

	private IContainer components;

	private static int pageControlspanelTypeIdentifier = 0;

	private static int publishingControlspanelTypeIdentifier = 1;

	private static int contentTypepanelTypeIdentifier = 2;

	/// <summary>Initializes this Web service.</summary>
	public SharepointPublishingToolboxService()
	{
		InitializeComponent();
	}

	private void InitializeComponent()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Dispose(bool disposing)
	{
		try
		{
			if (disposing && components != null)
			{
				components.Dispose();
			}
		}
		finally
		{
			base.Dispose(disposing);
		}
	}

	private PanelInfo[] FetchPanelsInformation(string contentTypeId, string cultureName)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(contentTypeId, "contentTypeId");
		CommonUtilities.ConfirmNotNull(cultureName, "cultureName");
		ULS.SendTraceTag(913323369u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SharepointPublishingToolboxService.FetchPanelsInformation({0}, {1})", contentTypeId, cultureName);
		SPUtility.EnsureAuthentication(SPContext.Current.Site.RootWeb);
		CultureInfo culture = new CultureInfo(cultureName);
		SPContentTypeCollection contentTypes = GetContentTypes();
		PanelInfo[] result = new PanelInfo[2]
		{
			GetPageControlsPanelInfo(contentTypes, culture),
			GetContentTypeControlsPanelInfo(contentTypes, contentTypeId, culture)
		};
		ULS.SendTraceTag(913323370u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SharepointPublishingToolboxService.FetchPanelsInformation ends", contentTypeId, cultureName);
		return result;
	}

	/// <summary>Fetches a list of toolbox panel information for the given page or page layout URL.</summary>
	/// <param name="pageLayoutUrl">A URL of a page layout master file in the master page gallery.</param>
	/// <param name="cultureName">A string that contains the name of the culture for which the panel information will be returned.</param>
	[WebMethod]
	public PanelInfo[] FetchPanelsInformationByUrl(string pageLayoutUrl, string cultureName)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(pageLayoutUrl, "pageLayoutUrl");
		CommonUtilities.ConfirmNotNull(cultureName, "cultureName");
		ULS.SendTraceTag(913323371u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SharepointPublishingToolboxService.FetchPanelsInformationByUrl({0}, {1})", pageLayoutUrl, cultureName);
		PanelInfo[] result = null;
		SPSite sPSite = SPContext.Current.Site;
		SPUtility.EnsureAuthentication();
		Uri uri = new Uri(pageLayoutUrl);
		string url = CommonUtilities.ConvertToAbsoluteUrl(uri.PathAndQuery, sPSite);
		SPWeb sPWeb = null;
		try
		{
			sPWeb = sPSite.OpenWeb();
			SPFile fileFromUrl = CommonUtilities.GetFileFromUrl(url, sPWeb);
			if (fileFromUrl != null && fileFromUrl.Exists)
			{
				SPListItem item = fileFromUrl.Item;
				SPContentTypeCollection contentTypes = GetContentTypes();
				ContentTypeIdFieldValue contentTypeIdFieldValue;
				try
				{
					contentTypeIdFieldValue = (ContentTypeIdFieldValue)item[FieldId.AssociatedContentType];
				}
				catch (ArgumentException)
				{
					SPContentType sPContentType = item.ContentType;
					while (contentTypes[sPContentType.Id] == null && sPContentType.Parent != null)
					{
						sPContentType = sPContentType.Parent;
					}
					contentTypeIdFieldValue = new ContentTypeIdFieldValue(sPContentType);
				}
				string text = contentTypeIdFieldValue.Id.ToString();
				SPContentType sPContentType2 = GetContentTypes()[contentTypeIdFieldValue.Id];
				if (sPContentType2 == null || !sPContentType2.Id.IsChildOf(ContentTypeId.Page))
				{
					CultureInfo culture = new CultureInfo(cultureName);
					string formattedStringEx = Resources.GetFormattedStringEx("ErrorInvalidAssociatedContentTypeId", culture, text, contentTypeIdFieldValue.StoredName, pageLayoutUrl);
					throw new SoapException(formattedStringEx, SoapException.ServerFaultCode);
				}
				result = FetchPanelsInformation(text, cultureName);
			}
		}
		finally
		{
			sPWeb?.Close();
		}
		ULS.SendTraceTag(913323372u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SharepointPublishingToolboxService.FetchPanelsInformationByUrl ends");
		return result;
	}

	/// <summary>Fetches the toolbox control list.</summary>
	/// <returns>Returns an XML string that contains a list that describes pre-bounds controls for all the fields in a given content type.</returns>
	/// <param name="controlListIds">A list of control list IDs. These items should be from the results of the prior call to <see cref="M:Microsoft.SharePoint.Publishing.WebServices.SharepointPublishingToolboxService.FetchPanelsInformationByUrl(System.String,System.String)" />).</param>
	/// <param name="cultureName"></param>
	[WebMethod]
	public string[] FetchControlLists(string[] controlListIds, string cultureName)
	{
		CommonUtilities.ConfirmNotNull(cultureName, "cultureName");
		ULS.SendTraceTag(913323373u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SharepointPublishingToolboxService.FetchControlLists(, {0})", cultureName);
		SPUtility.EnsureAuthentication(SPContext.Current.Site.RootWeb);
		CultureInfo culture = new CultureInfo(cultureName);
		CommonUtilities.ConfirmNotNull(controlListIds, "controlListIds");
		SPContentTypeCollection contentTypes = GetContentTypes();
		TagNameCreator tagCreator = new TagNameCreator();
		string[] array = new string[controlListIds.Length];
		for (int i = 0; i < controlListIds.Length; i = checked(i + 1))
		{
			string text = controlListIds[i];
			if (text == publishingControlspanelTypeIdentifier.ToString())
			{
				array[i] = "";
			}
			else if (contentTypes != null)
			{
				SPContentTypeId id = new SPContentTypeId(text);
				SPContentType sPContentType = contentTypes[id];
				if (sPContentType == null)
				{
					string formattedStringEx = Resources.GetFormattedStringEx("ErrorContentTypeNotFound", culture, text);
					ULS.SendTraceTag(913323374u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "The content type {0} is not found", text);
					SoapException ex = new SoapException(formattedStringEx, SoapException.ClientFaultCode);
					throw ex;
				}
				array[i] = GetInfoFromCT(sPContentType, contentTypes, tagCreator, culture);
			}
		}
		ULS.SendTraceTag(913323375u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SharepointPublishingToolboxService.GetCustomControlLists ends");
		return array;
	}

	private static ArrayList GetFilteredFields(SPFieldCollection fields, SPFieldCollection referenceFields)
	{
		ArrayList arrayList = new ArrayList();
		foreach (SPField field in fields)
		{
			if (!CommonUtilities.DoesFieldExists(referenceFields, field.Id))
			{
				arrayList.Add(field);
			}
		}
		return arrayList;
	}

	internal static ArrayList FilterOutPageFields(SPContentType contentType, SPContentTypeCollection contentTypes)
	{
		if (contentType.Id != ContentTypeId.Page && contentType.Id.IsChildOf(ContentTypeId.Page))
		{
			SPContentType sPContentType = contentTypes[ContentTypeId.Page];
			return GetFilteredFields(contentType.Fields, sPContentType.Fields);
		}
		return new ArrayList(contentType.Fields);
	}

	private static string GetInfoFromCT(SPContentType contentType, SPContentTypeCollection contentTypes, TagNameCreator tagCreator, CultureInfo culture)
	{
		StringWriter stringWriter = new StringWriter(new StringBuilder(), CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		try
		{
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("ControlsList");
			TagInfo tagInfo = null;
			TagInfo tagInfo2 = null;
			ArrayList arrayList = FilterOutPageFields(contentType, contentTypes);
			foreach (SPField item in arrayList)
			{
				if (item.Hidden)
				{
					continue;
				}
				Type fieldRenderingControlType = GetFieldRenderingControlType(item);
				tagInfo2 = tagCreator.GetTag(fieldRenderingControlType);
				if (tagInfo != tagInfo2)
				{
					if (tagInfo != null)
					{
						xmlTextWriter.WriteEndElement();
					}
					tagInfo = tagInfo2;
					xmlTextWriter.WriteStartElement("Assembly");
					xmlTextWriter.WriteAttributeString("Name", tagInfo2.assemblyName);
					xmlTextWriter.WriteAttributeString("Namespace", tagInfo2.namespaceName);
					xmlTextWriter.WriteAttributeString("TagPrefix", tagInfo2.name);
				}
				xmlTextWriter.WriteStartElement("Control");
				string title = item.Title;
				string text = item.Id.ToString();
				xmlTextWriter.WriteAttributeString("Name", title);
				xmlTextWriter.WriteAttributeString("Title", item.Title);
				string formattedStringEx = Resources.GetFormattedStringEx("ToolboxControlDescription", culture, item.Title, item.TypeAsString);
				xmlTextWriter.WriteAttributeString("Description", formattedStringEx);
				xmlTextWriter.WriteAttributeString("Template", string.Format(culture, "<{{0}}:{0} FieldName=\"{1}\" runat=\"server\"></{{0}}:{0}>", new object[2] { fieldRenderingControlType.Name, text }));
				xmlTextWriter.WriteEndElement();
			}
			if (tagInfo2 != null)
			{
				xmlTextWriter.WriteEndElement();
			}
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndDocument();
			return stringWriter.GetStringBuilder().ToString();
		}
		finally
		{
			xmlTextWriter?.Close();
			stringWriter?.Close();
		}
	}

	internal static Type GetFieldRenderingControlType(SPField field)
	{
		if (field.FieldRenderingControl != null)
		{
			BaseFieldControl fieldRenderingControl = field.FieldRenderingControl;
			if (fieldRenderingControl.GetType().Equals(typeof(RichTextField)))
			{
				return typeof(NoteField);
			}
			return fieldRenderingControl.GetType();
		}
		return typeof(FormField);
	}

	private PanelInfo GetContentTypeControlsPanelInfo(SPContentTypeCollection contentTypes, string contentTypeIdString, CultureInfo culture)
	{
		SPContentTypeId id = new SPContentTypeId(contentTypeIdString);
		SPContentType sPContentType = contentTypes[id];
		PanelInfo panelInfo = default(PanelInfo);
		return new PanelInfo
		{
			displayName = Resources.GetFormattedStringEx("ToolboxPanelNameContentTypeControls", culture, sPContentType.Name),
			controlListId = contentTypeIdString,
			panelTypeIdentifier = contentTypepanelTypeIdentifier
		};
	}

	private PanelInfo GetPageControlsPanelInfo(SPContentTypeCollection contentTypes, CultureInfo culture)
	{
		SPContentType sPContentType = contentTypes[ContentTypeId.Page];
		PanelInfo panelInfo = default(PanelInfo);
		return new PanelInfo
		{
			displayName = Resources.GetStringEx("ToolboxPanelNamePageControls", culture),
			controlListId = sPContentType.Id.ToString(),
			panelTypeIdentifier = pageControlspanelTypeIdentifier
		};
	}

	private SPContentTypeCollection GetContentTypes()
	{
		return SPContext.Current.Site.RootWeb.ContentTypes;
	}
}
