using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a custom site template.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPCustomWebTemplate : SPWebTemplate
{
	private SPPersistedFile m_templateImage;

	private string m_strFileName;

	private int m_globalId;

	private bool m_bFarmWideTemplate;

	/// <summary>Gets the file name of the .stp file containing the custom site template.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the file name; for example, "MyCustomSiteTemplate.stp". </returns>
	public string FileName => m_strFileName;

	/// <summary>Gets the ID of the custom site template.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that identifies the template.</returns>
	public int GlobalId => m_globalId;

	/// <summary>Gets the file that contains the image of the site template.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.SPPersistedFile" /> representing the file that contains the image.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPPersistedFile TemplateImage => m_templateImage;

	public override bool IsFarmWideTemplate => m_bFarmWideTemplate;

	internal SPCustomWebTemplate(int globalId, int templateId, string strName, string strTitle, string strDescription, string strImageUrl, bool bUnique, bool bHidden, uint LocaleId, string strProvisionAssembly, string strProvisionClass, string strProvisionData, bool bRootWebOnly, bool bSubWebOnly, string sFilterCategories, string sDisplayCategory)
		: base(templateId, strName, strTitle, strDescription, strImageUrl, 3, bUnique, bHidden, LocaleId, strProvisionAssembly, strProvisionClass, strProvisionData, bRootWebOnly, bSubWebOnly, sFilterCategories, sDisplayCategory, null, bAllowGlobalFeatureAssociations: false, Guid.Empty, bSupportsMultilingualUI: true, null)
	{
		m_globalId = globalId;
		m_strFileName = strName;
	}

	internal SPCustomWebTemplate(SPPersistedCustomWebTemplate wt)
		: base(wt.TemplateId, wt.Name, wt.Title, wt.Description, "/" + SPUtility.ContextLayoutsFolder + "/images/custprev.png", 3, bUnique: false, bHidden: false, wt.LocaleId, null, null, null, bRootWebOnly: false, bSubWebOnly: false, null, null, null, bAllowGlobalFeatureAssociations: false, Guid.Empty, bSupportsMultilingualUI: true, null)
	{
		m_templateImage = wt.TemplateImage;
		m_globalId = wt.GlobalId;
		m_strFileName = wt.FileName;
		m_bFarmWideTemplate = true;
	}
}
