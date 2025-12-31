using System;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a list definition or a list template, which defines the fields and views for a list. List definitions are contained in files within \\Program Files\Common Files\Microsoft Shared\Web Server Extensions\12\TEMPLATE\FEATURES, but list templates are created through the user interface or through the object model when a list is saved as a template.</summary>
[ClientCallableType(Name = "ListTemplate", ServerTypeId = "d772ecd1-daa3-4cb1-9ea1-feea1e383fb2", ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", SampleUrl = "{apiroot}/web/ListTemplates({templatename})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPListTemplate
{
	/// <summary>Specifies whether to display Quick Launch links to lists created through the list template.</summary>
	[ClientCallableType(ServerTypeId = "{a5cbd08d-0816-4c32-86f5-0b2bf81286bb}")]
	public enum QuickLaunchOptions
	{
		/// <summary>Do not display a link to the list in the Quick Launch. Value = 0.</summary>
		Off,
		/// <summary>Display a link to the list in the Quick Launch. Value = 1.</summary>
		On,
		/// <summary>Display a link to the list in the Quick Launch if the OnQuickLaunch attibute of the ListTemplate element in the Feature's element XML file equals TRUE. Value = 2.</summary>
		[ClientCallable(Name = "DefaultValue")]
		Default
	}

	private const string SCHEMAXML = "schema.xml";

	private string m_strName;

	private string m_strInternalName;

	private string m_strDescription;

	private SPBaseType m_BaseType;

	private Guid m_featidThisTemplate;

	private SPListTemplateType m_Type;

	private string m_strImageUrl;

	private bool m_bHidden;

	private bool m_bUnique;

	private bool m_bQuickLaunch;

	private bool m_bUseRootFolderForNav;

	private string m_strFullXml;

	private string m_strDocumentTemplate;

	private bool m_bIsCustomTemplate;

	private bool m_bSupportFolder;

	private string m_strNewPage;

	private string m_strEditPage;

	private SPListCategoryType m_categoryType;

	private string m_syncType;

	/// <summary>Gets the display name for the list definition or list template. </summary>
	/// <returns>A string that contains the name.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Name => m_strName;

	/// <summary>Gets the internal name used for the list definition or list template. </summary>
	/// <returns>A string that contains the internal name, which for list templates includes the .stp file name extension.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string InternalName => m_strInternalName;

	/// <summary>Gets the description of the list definition or list template that is displayed in the user interface. </summary>
	/// <returns>A string that contains the description of the list template.</returns>
	[ClientCallable]
	public string Description => m_strDescription;

	/// <summary>Gets the base type for the list definition or list template. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPBaseType" /> value that indicates the base type.</returns>
	[ClientCallable]
	public SPBaseType BaseType => m_BaseType;

	/// <summary>Gets the ID of the Feature containing the list definition. </summary>
	/// <returns>A System.Guid object that indicates the Feature ID.</returns>
	[ClientCallable]
	public Guid FeatureId => m_featidThisTemplate;

	[ClientCallable(Name = "ListTemplateTypeKind")]
	public int Type_Client => (int)m_Type;

	/// <summary>Gets the type of the list definition or list template. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that represents the type.</returns>
	public SPListTemplateType Type => m_Type;

	/// <summary>Gets the relative path, based on the server, for the image used to represent the list definition or list template. </summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST be a server-relative URL or an absolute URL.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string ImageUrl => m_strImageUrl;

	/// <summary>Gets a Boolean value that specifies whether the list definition or list template is hidden from Web site users and does not appear as an option on the Create page. </summary>
	/// <returns>true if the list template is hidden from users; otherwise, false.</returns>
	[ClientCallable]
	public bool Hidden => m_bHidden;

	/// <summary>Gets a Boolean value that indicates whether only one instance of the list type can be created through the template, and that the template cannot be used to create a list through the object model or user interface.</summary>
	/// <returns>true if only one instance of the list type can be created through the template; otherwise, false.</returns>
	[ClientCallable]
	public bool Unique => m_bUnique;

	/// <summary>Gets a Boolean value that specifies whether any list created with the list definition or list template is displayed on the Quick Launch bar. </summary>
	/// <returns>true if the list is displayed on the Quick Launch bar; otherwise, false</returns>
	[ClientCallable]
	public bool OnQuickLaunch => m_bQuickLaunch;

	internal bool UseRootFolderForNavigation => m_bUseRootFolderForNav;

	/// <summary>Gets a Boolean value indicating whether folders can be created within lists created through the list definition or template. </summary>
	/// <returns>true if folders can be created; otherwise, false.</returns>
	[ClientCallable]
	public bool AllowsFolderCreation => m_bSupportFolder;

	/// <summary>Gets a Boolean value that indicates whether the <see cref="T:Microsoft.SharePoint.SPListTemplate" /> object represents a list template, in other words, a template contained within an .stp file (custom template file).</summary>
	/// <returns>true if the list template is a custom template; otherwise, false.</returns>
	[ClientCallable]
	public bool IsCustomTemplate => m_bIsCustomTemplate;

	/// <summary>Gets the name of a custom page used as the page for creating a new list through the list template.</summary>
	/// <returns>A string that contains the name of the custom application page.</returns>
	public string NewPage => m_strNewPage;

	/// <summary>Gets the name of a custom application page (/_layouts) used as the page for editing list properties for lists created through the list template.</summary>
	/// <returns>A string that contains the name of the custom application page.</returns>
	public string EditPage => m_strEditPage;

	/// <summary>Gets the ID of the document template associated with the list definition or list template.</summary>
	/// <returns>A string that contains the ID, which by default equals 101 for document libraries.</returns>
	public string DocumentTemplate => m_strDocumentTemplate;

	/// <summary>Gets the schema that describes the list definition. </summary>
	/// <returns>A string in Collaborative Application Markup Language that contains the schema.</returns>
	public string SchemaXml
	{
		get
		{
			if (IsCustomTemplate)
			{
				throw new SPException(SPResource.GetString("CustomTemplateSchemaXmlNotSupported"));
			}
			return m_strFullXml;
		}
	}

	internal XmlDocument GlobalSchemaXmlDocument
	{
		get
		{
			XmlDocument result = null;
			if (FeatureId != Guid.Empty)
			{
				SPFeatureDefinition sPFeatureDefinition = SPFarm.Local.FeatureDefinitions[FeatureId];
				if (null != sPFeatureDefinition)
				{
					string featureRelativePath = InternalName + Path.DirectorySeparatorChar + "schema.xml";
					result = sPFeatureDefinition.SPFeatureDefinitionContext.LoadFileAsXmlDocument(sPFeatureDefinition, featureRelativePath);
				}
				return result;
			}
			throw new NotImplementedException();
		}
		set
		{
			if (FeatureId != Guid.Empty)
			{
				SPFeatureDefinition sPFeatureDefinition = SPFarm.Local.FeatureDefinitions[FeatureId];
				if (null != sPFeatureDefinition)
				{
					string text = InternalName + Path.DirectorySeparatorChar + "schema.xml";
					string rootDirectoryFullPath = sPFeatureDefinition.SPFeatureDefinitionContext.GetRootDirectoryFullPath(sPFeatureDefinition);
					string path = rootDirectoryFullPath + Path.DirectorySeparatorChar + text;
					try
					{
						System.IO.File.WriteAllText(path, value.OuterXml);
						return;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(862939255u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", ex.ToString());
						throw;
					}
				}
				throw new NotImplementedException();
			}
			throw new NotImplementedException();
		}
	}

	internal XmlDocument SchemaXmlDocument
	{
		get
		{
			SPWeb web = SPContext.Current.Web;
			XmlDocument xmlDocument = new XmlDocument();
			if (FeatureId != Guid.Empty)
			{
				SPFeatureDefinition definition = SPFeatureDefinition.GetDefinition(FeatureId, web.Site, web);
				if (definition == null)
				{
					throw new ArgumentException(SPResource.GetString("FeatureNotInstalled", FeatureId));
				}
				string featureRelativePath = InternalName + Path.DirectorySeparatorChar + "schema.xml";
				return definition.SPFeatureDefinitionContext.LoadFileAsLocalizedXmlDocument(definition, featureRelativePath, web.LanguageCulture);
			}
			throw new NotImplementedException();
		}
	}

	/// <summary>Gets the category type of the list definition or template.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPListCategoryType" /> value that indicates the category type.</returns>
	public SPListCategoryType CategoryType => m_categoryType;

	internal string SyncType => m_syncType;

	internal SPListTemplate(string name, string internalName, string description, SPBaseType baseType, Guid featidTemplate, SPListTemplateType type, string imageUrl, bool hidden, bool unique, bool onQuickLaunch, bool useRootFolderForNav, bool allowsfoldercreation, string fullXml, string documentTemplate, bool isCustomTemplate, string NewPage, string EditPage, SPListCategoryType categoryType, string syncType)
	{
		m_strName = name;
		m_strInternalName = internalName;
		m_strDescription = description;
		m_BaseType = baseType;
		m_featidThisTemplate = featidTemplate;
		m_Type = type;
		m_strImageUrl = imageUrl;
		m_bHidden = hidden;
		m_bUnique = unique;
		m_bQuickLaunch = onQuickLaunch;
		m_bUseRootFolderForNav = useRootFolderForNav;
		m_strFullXml = fullXml;
		m_strDocumentTemplate = documentTemplate;
		m_bIsCustomTemplate = isCustomTemplate;
		m_bSupportFolder = allowsfoldercreation;
		m_strNewPage = NewPage;
		m_strEditPage = EditPage;
		m_categoryType = categoryType;
		m_syncType = syncType;
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Stream GetGlobalSchemaXml()
	{
		ChunkStringBuilder chunkStringBuilder = new ChunkStringBuilder();
		XmlWriter xmlWriter = chunkStringBuilder.CreateXmlWriter();
		GlobalSchemaXmlDocument?.DocumentElement.WriteTo(xmlWriter);
		if (RESTfulOperationContext.Current != null)
		{
			RESTfulOperationContext.Current.ResponseStreamContentType = "application/xml; charset=utf-8";
		}
		xmlWriter.Close();
		return chunkStringBuilder.CreateUTF8ReadonlyStream();
	}

	internal SPContentType GetDefaultDocumentContentType(SPWeb web)
	{
		if (CategoryType == SPListCategoryType.Libraries && !IsCustomTemplate && FeatureId != Guid.Empty && SchemaXmlDocument.DocumentElement.SelectSingleNode("/List/MetaData/ContentTypes/ContentTypeRef[1]") is XmlElement { HasAttributes: not false } xmlElement)
		{
			try
			{
				SPContentTypeId id = new SPContentTypeId(xmlElement.GetAttribute("ID"));
				if (id.IsChildOf(SPBuiltInContentTypeId.Document))
				{
					return web.AvailableContentTypes[id];
				}
			}
			catch (ArgumentException)
			{
			}
		}
		return null;
	}
}
