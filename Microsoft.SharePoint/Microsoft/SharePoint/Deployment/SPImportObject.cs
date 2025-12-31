using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Encapsulates information about deployment objects that are selected for import.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPImportObject : SPDeploymentObject
{
	private string m_targetParentUrl;

	private bool m_isDependency;

	private string m_sourceUrl;

	private string m_targetName;

	/// <summary>Gets the URL to the source location of the object that is being imported.</summary>
	/// <returns>Returns a string representation of the URL.</returns>
	public string SourceUrl
	{
		get
		{
			return m_sourceUrl;
		}
		internal set
		{
			m_sourceUrl = value;
		}
	}

	/// <summary>Gets or sets the URL to the parent of the import object on the destination site collection.</summary>
	/// <returns>Returns a string representation of the URL.</returns>
	public string TargetParentUrl
	{
		get
		{
			return m_targetParentUrl;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_targetParentUrl = value;
			if (m_targetParentUrl.StartsWith("http"))
			{
				m_targetParentUrl = SPUtilityInternal.GetServerRelUrlFromFullUrl(m_targetParentUrl);
			}
			if (!m_targetParentUrl.EndsWith("/"))
			{
				m_targetParentUrl += "/";
			}
			if (!m_targetParentUrl.StartsWith("/"))
			{
				m_targetParentUrl = "/" + m_targetParentUrl;
			}
		}
	}

	/// <summary>Gets or sets the name of the target of the import operation. This property is only valid for objects that have the object type <see cref="F:Microsoft.SharePoint.Deployment.SPDeploymentObjectType.Web" />.</summary>
	/// <returns>Returns a string representation of the target name.</returns>
	public string TargetName
	{
		get
		{
			return m_targetName;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (base.Type != SPDeploymentObjectType.Web)
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Target name is only supported for objects of type SPDeploymentObjectType.Web"));
			}
			m_targetName = value;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the import object is being imported together with its parent object.</summary>
	/// <returns>Returns true if the object is imported with its parent object.</returns>
	public bool IsDependency => m_isDependency;

	internal string ListItemTargetIntId { get; set; }

	internal string ListItemSourceIntId { get; set; }

	internal SPImportObject()
	{
	}

	internal SPImportObject(Guid objectId, SPDeploymentObjectType objectType, Guid parentId, string sourceUrl, string targetParentUrl, string targetName, bool isDependency)
		: base(objectId, objectType, parentId)
	{
		m_sourceUrl = sourceUrl;
		m_targetParentUrl = targetParentUrl;
		m_isDependency = isDependency;
		m_targetName = targetName;
	}

	internal SPImportObject(Guid objectId, SPDeploymentObjectType objectType, string sourceUrl)
		: base(objectId, objectType, Guid.Empty)
	{
		m_sourceUrl = sourceUrl;
	}
}
