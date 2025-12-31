using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a site definition configuration or site template that is used to create SharePoint sites. </summary>
[ClientCallableType(Name = "WebTemplate", ServerTypeId = "{2be10268-4be1-4b5a-850d-d06b137a9c40}", SampleUrl = "{apiroot}/web/GetAvailableWebTemplates({languageid},{includecrosslanguage})/getbyname({templatename})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
[Upgradable]
public class SPWebTemplate
{
	/// <summary>Specifies the type of a site definition.</summary>
	public enum WebTemplate
	{
		/// <summary>Not used. Value = -1.</summary>
		Invalid = -1,
		/// <summary>Standard team collaboration site. Value = 1.</summary>
		TeamCollaborationSite = 1,
		/// <summary>Meetings Workspace site. Value = 2.</summary>
		Meetings = 2,
		/// <summary>Administrative site. Value = 3.</summary>
		CentralAdmin = 3,
		/// <summary>Wiki site. Value = 4.</summary>
		Wiki = 4,
		/// <summary>Blog site. Value = 9.</summary>
		Blog = 9,
		TenantAdmin = 16,
		App = 17,
		AppCatalog = 18,
		MySitePersonalWebTemplate = 21,
		MySiteHostWebTemplateID = 54,
		GroupWebTemplateID = 64
	}

	/// <summary>Specifies the type of team collaboration site definition.</summary>
	public enum TeamCollaborationSiteConfiguration : short
	{
		/// <summary>Standard SharePoint site.</summary>
		Default,
		/// <summary>Blank site.</summary>
		Blank,
		/// <summary> Document workspace site.</summary>
		DocumentWorkspace
	}

	/// <summary>The name of the site definition used for Team sites. Value = "STS". </summary>
	public const string WebTemplateSTS = "STS";

	/// <summary>The name of the site definition used for a Meetings sites. Value = "MPS". </summary>
	public const string WebTemplateMWS = "MPS";

	/// <summary>The name of the site definition used for wiki sites. Value = "WIKI".</summary>
	public const string WebTemplateWIKI = "WIKI";

	/// <summary>The name of the site definition used for blog sites. Value = "BLOG".</summary>
	public const string WebTemplateBLOG = "BLOG";

	internal const string WebTemplateCentralAdmin = "CENTRALADMIN";

	internal const string WebTemplateGlobal = "GLOBAL";

	internal const string WebTemplateGlobal_ = "GLOBAL#";

	internal const int GlobalWebTemplateId = 0;

	internal const int GlobalWebTemplateAddOnConfigId = 0;

	internal const int GlobalWebTemplateAddOnSolutionGallery = 1;

	internal const int GlobalWebTemplateAddOnThemeGallery = 2;

	internal const int GlobalWebTemplateAddOnStyleLibrary = 3;

	internal const int GlobalWebTemplateMWSAddOnConfigId = 5;

	internal const int GlobalWebTemplateAddOnDesignGallery = 6;

	internal const int GlobalWebTemplateAddOnAppDataCatalog = 7;

	internal const string OnetXmlFileName = "onet.xml";

	private SPUpgradeContext m_UpgradeContext;

	private int m_nID;

	private uint m_LCID;

	private string m_strTitle;

	private string m_strName;

	private string m_strBaseName;

	private int m_iConfiguration;

	private bool m_bUnique;

	private bool m_bHidden;

	private string m_strDescription;

	private string m_strImageUrl;

	private int m_verProduct;

	private string m_strProvisionAssembly;

	private string m_strProvisionClass;

	private string m_strProvisionData;

	private bool m_bRootWebOnly;

	private bool m_bHideInSelfServiceCreation;

	private string m_strDarkDeploymentFeatureId;

	private bool m_bSubWebOnly;

	private string m_strFilterCategories;

	private string m_strFilterCategoryDisplay;

	private string m_strSetupPath;

	private bool m_bUpgradeRootWebs;

	private bool m_bAllowGlobalFeatureAssociations;

	private Guid m_VisibilityFeatureDependencyId;

	private bool m_bSupportsMultilingualUI;

	private string m_strUserLicensingId;

	internal SPUpgradeContext UpgradeContext
	{
		get
		{
			if (m_UpgradeContext == null)
			{
				m_UpgradeContext = new SPUpgradeContext();
			}
			return m_UpgradeContext;
		}
	}

	public virtual bool IsFarmWideTemplate => true;

	/// <summary>Gets the locale ID of the site definition configuration or site template.</summary>
	/// <returns>An <see cref="T:System.UInt32" /> that specifies the locale ID. </returns>
	[ClientCallableProperty(RESTfulPropertyType = typeof(int))]
	public uint Lcid => m_LCID;

	/// <summary>Gets the ID for the site definition configuration or site template. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that specifies the ID. </returns>
	[ClientCallable(Name = "Id")]
	public int ID => m_nID;

	/// <summary>Gets the display name for the site definition configuration or site template. </summary>
	/// <returns>A <see cref="T:System.String" /> that contains the display name.</returns>
	[ClientCallable]
	public string Title => m_strTitle;

	/// <summary>Gets the name of the site definition configuration or site template. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name; for example, "STS#0" or "MyCustomSiteTemplate.stp".</returns>
	[ClientCallable]
	public string Name => m_strName;

	internal string BaseName => m_strBaseName;

	internal int Configuration => m_iConfiguration;

	/// <summary>Gets a value that indicates whether the site created from the site definition configuration or site template inherits from its parent site. </summary>
	/// <returns>true if the subsite created from the site definition configuration or site template does not inherit from its parent site; otherwise, false.</returns>
	[Obsolete("IsUnique has been deprecated.")]
	public bool IsUnique => m_bUnique;

	/// <summary>Gets a value that indicates whether the site definition configuration is displayed in the user interface as one of the optional configurations used for creating new sites. </summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> represents a site definition configuration and the configuration is not displayed; otherwise, false.</returns>
	[ClientCallable]
	public bool IsHidden => m_bHidden;

	/// <summary>Gets the description for the site definition configuration or site template. </summary>
	/// <returns>A <see cref="T:System.String" /> that contains the description.</returns>
	[ClientCallable]
	public string Description => m_strDescription;

	/// <summary>Gets the URL to the image that is used to represent the site definition configuration or site template in the user interface of Windows SharePoint Services 3.0. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL as a virtual directory beginning with "/_layouts/".</returns>
	[ClientCallable]
	public string ImageUrl => m_strImageUrl;

	/// <summary>Gets a value that indicates whether the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> object is a custom site definition configuration or is, instead, a site template. </summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> object is a custom site template; otherwise, false, which means it is a site definition configuration.</returns>
	public bool IsCustomTemplate
	{
		get
		{
			if (!(this is SPCustomWebTemplate))
			{
				return this is SPFeatureWebTemplate;
			}
			return true;
		}
	}

	/// <summary>Gets the name of an assembly that contains a class that provides logic for provisioning sites created through the site definition configuration or site template. </summary>
	/// <returns>A <see cref="T:System.String" /> that contains the name of the assembly.</returns>
	public string ProvisionAssembly => m_strProvisionAssembly;

	/// <summary>Gets the name of a class that provides logic for provisioning sites created through the site definition configuration or site template. </summary>
	/// <returns>A <see cref="T:System.String" /> that contains the name of the class.</returns>
	public string ProvisionClass => m_strProvisionClass;

	/// <summary>Specifies custom data to pass to the site provisioning handler for creating sites. </summary>
	/// <returns>A <see cref="T:System.String" /> that contains the custom data.</returns>
	public string ProvisionData => m_strProvisionData;

	/// <summary>Gets a value that indicates whether the site definition configuration or site template is applicable to only the root site in the site collection.  </summary>
	/// <returns>true if the template or configuration applies only to root sites; otherwise, false. The default is false.</returns>
	[ClientCallable]
	public bool IsRootWebOnly => m_bRootWebOnly;

	internal bool IsHideInSelfServiceCreation => m_bHideInSelfServiceCreation;

	internal string DarkDeploymentFeatureId => m_strDarkDeploymentFeatureId;

	/// <summary>Gets a value that indicates whether the site definition configuration or site template is applicable only to subsites created within the site collection. </summary>
	/// <returns>true if the template or configuration applies only to subsites; otherwise, false.</returns>
	[ClientCallable]
	public bool IsSubWebOnly => m_bSubWebOnly;

	/// <summary>Gets the legacy category of the site that served as the source for the template when <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> represents a custom site template.  </summary>
	/// <returns>null, if the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> represents a site definition configuration instead of a site template."Meetings", if the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> represents a site template and the source site from which it was created uses any of the configurations in the MPS site definition."Collaboration", if the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> represents a site template and the source site from which it was created uses a configuration from any other site definition, such as STS, BLOG, or WIKI. </returns>
	public string FilterCategories => m_strFilterCategories;

	/// <summary>Gets the name, as it appears in the user interface, of the category of site definition configurations and site templates to which the <see cref="T:Microsoft.SharePoint.SPWebTemplate" /> belongs. </summary>
	/// <returns>A <see cref="T:System.String" /> that identifies the category of the site definition configuration.</returns>
	[ClientCallable]
	public string DisplayCategory => m_strFilterCategoryDisplay;

	/// <summary>Gets a value that indicates whether global Feature associations are allowed on sites created with the site definition configuration or site template. </summary>
	/// <returns>true if global Feature associations are allowed; otherwise, false.</returns>
	public bool AllowGlobalFeatureAssociations => m_bAllowGlobalFeatureAssociations;

	/// <summary>Gets the GUID that identifies a Feature on which the site definition configuration or site template depends.</summary>
	/// <returns>A <see cref="T:System.Guid" /> that identifies a Feature on which the site definition configuration or template depends. The default is all zeros.</returns>
	public Guid VisibilityFeatureDependencyId => m_VisibilityFeatureDependencyId;

	public bool SupportsMultilingualUI => m_bSupportsMultilingualUI;

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string UserLicensingId => m_strUserLicensingId;

	public virtual int CompatibilityLevel => Microsoft.SharePoint.Utilities.SPUtility.GetNormalizedProductVersion(m_verProduct);

	internal int ProductVersion => m_verProduct;

	internal string SetupPath => m_strSetupPath;

	internal bool UpgradeRootWebs
	{
		get
		{
			return m_bUpgradeRootWebs;
		}
		set
		{
			m_bUpgradeRootWebs = value;
		}
	}

	internal bool IsWebTemplateFromFeature => this is SPFeatureWebTemplate;

	internal SPWebTemplate(int nID, string strName, string strTitle, string strDescription, string strImageUrl, int verProduct, bool bUnique, bool bHidden, uint LCID, string strProvisionAssembly, string strProvisionClass, string strProvisionData, bool bRootWebOnly, bool bSubWebOnly, string strFilterCategories, string strDisplayCategory, string strSetupPath, bool bAllowGlobalFeatureAssociations, Guid visibilityFeatureDependencyId, bool bSupportsMultilingualUI, string strUserLicensingId)
		: this(nID, strName, strTitle, strDescription, strImageUrl, verProduct, bUnique, bHidden, LCID, strProvisionAssembly, strProvisionClass, strProvisionData, bRootWebOnly, bSubWebOnly, strFilterCategories, strDisplayCategory, strSetupPath, bAllowGlobalFeatureAssociations, visibilityFeatureDependencyId, bSupportsMultilingualUI, bHideInSelfServiceCreation: false, strUserLicensingId, string.Empty)
	{
	}

	internal SPWebTemplate(int nID, string strName, string strTitle, string strDescription, string strImageUrl, int verProduct, bool bUnique, bool bHidden, uint LCID, string strProvisionAssembly, string strProvisionClass, string strProvisionData, bool bRootWebOnly, bool bSubWebOnly, string strFilterCategories, string strDisplayCategory, string strSetupPath, bool bAllowGlobalFeatureAssociations, Guid visibilityFeatureDependencyId, bool bSupportsMultilingualUI, bool bHideInSelfServiceCreation, string strUserLicensingId, string strDarkDeploymentFeatureId)
	{
		m_nID = nID;
		m_strTitle = strTitle;
		m_strName = strName;
		InitBaseNameAndConfig();
		m_strDescription = strDescription;
		m_strImageUrl = strImageUrl;
		m_verProduct = verProduct;
		m_bUnique = bUnique;
		m_bHidden = bHidden;
		m_LCID = LCID;
		m_strProvisionAssembly = strProvisionAssembly;
		m_strProvisionClass = strProvisionClass;
		m_strProvisionData = strProvisionData;
		m_bRootWebOnly = bRootWebOnly;
		m_bSubWebOnly = bSubWebOnly;
		m_strFilterCategories = strFilterCategories;
		m_strFilterCategoryDisplay = strDisplayCategory;
		m_strSetupPath = strSetupPath;
		m_bAllowGlobalFeatureAssociations = bAllowGlobalFeatureAssociations;
		m_VisibilityFeatureDependencyId = visibilityFeatureDependencyId;
		m_bSupportsMultilingualUI = bSupportsMultilingualUI;
		m_bHideInSelfServiceCreation = bHideInSelfServiceCreation;
		m_strUserLicensingId = strUserLicensingId;
		m_strDarkDeploymentFeatureId = strDarkDeploymentFeatureId;
	}

	/// <summary>Returns a culture-invariant string that describes the site definition configuration or site template. </summary>
	/// <returns>A culture-invariant <see cref="T:System.String" /> describing the template or configuration.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string text = string.Format(CultureInfo.InvariantCulture, "{0} - %LCID%{1} - %GTID%_GLOBAL_#{2} - %TMPLID%{3}", Title, Lcid, ID, Name);
		if (Description.Length > 0)
		{
			text += string.Format(CultureInfo.InvariantCulture, "\r\n     {0}", new object[1] { Description });
		}
		return text + string.Format(CultureInfo.InvariantCulture, "\r\n\r\n");
	}

	private void InitBaseNameAndConfig()
	{
		string[] array = m_strName.Split('#');
		m_strBaseName = array[0];
		if (array.Length > 1)
		{
			try
			{
				m_iConfiguration = Convert.ToInt32(array[1], CultureInfo.InvariantCulture);
				return;
			}
			catch
			{
				m_iConfiguration = 0;
				return;
			}
		}
		m_iConfiguration = 0;
	}
}
