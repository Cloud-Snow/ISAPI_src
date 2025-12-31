using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Provides information about specific objects selected for export, and provides methods to direct how they are exported to the content migration package.</summary>
[Serializable]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType("DeploymentObject")]
public sealed class SPExportObject : SPDeploymentObject
{
	private string m_Url;

	private bool m_excludeChildren;

	private SPIncludeDescendants m_includeDescendants = SPIncludeDescendants.Content;

	private SPChangeToken m_exportChangeToken;

	/// <summary>Gets or sets the URL of the object being exported.</summary>
	/// <returns>Returns the string URL of the object being exported.</returns>
	[XmlAttribute(AttributeName = "Url")]
	public string Url
	{
		get
		{
			return m_Url;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				if (value.StartsWith("http"))
				{
					value = SPUtilityInternal.GetServerRelUrlFromFullUrl(value);
				}
				if (!SPUtility.StsStartsWith(value, "/"))
				{
					value = "/" + value;
				}
			}
			m_Url = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to include or exclude children of the specified export object.</summary>
	/// <returns>true to exclude the children of the object from the export; otherwise false. The default is false.</returns>
	[XmlAttribute(AttributeName = "ExcludeChildren")]
	public bool ExcludeChildren
	{
		get
		{
			return m_excludeChildren;
		}
		set
		{
			m_excludeChildren = value;
			m_includeDescendants = (m_excludeChildren ? SPIncludeDescendants.Content : SPIncludeDescendants.All);
		}
	}

	/// <summary>Gets or sets a SPIncludeDescendants enumeration integer value that specifies whether to include all descendants, no descendants, or only descendants that represent content types.</summary>
	/// <returns>Returns 0 if no descendants are included; returns 1 if only content-type descendants are included; returns 2 if all descendants are included.</returns>
	[XmlAttribute(AttributeName = "IncludeDescendants")]
	public SPIncludeDescendants IncludeDescendants
	{
		get
		{
			return m_includeDescendants;
		}
		set
		{
			if (value < SPIncludeDescendants.None || value > SPIncludeDescendants.All)
			{
				throw new InvalidEnumArgumentException();
			}
			m_includeDescendants = value;
		}
	}

	/// <summary>Gets or sets a string representing a change token to support incremental export operations.</summary>
	/// <returns>Returns the change token for the export operation.</returns>
	[XmlAttribute(AttributeName = "ExportChangeToken")]
	public string ExportChangeToken
	{
		get
		{
			if (!(m_exportChangeToken == null))
			{
				return m_exportChangeToken.ToString();
			}
			return null;
		}
		set
		{
			m_exportChangeToken = ((value != null) ? new SPChangeToken(value) : null);
		}
	}

	/// <summary>Instantiates a new, nonparameterized instance of the SPExportObject class. </summary>
	public SPExportObject()
	{
	}

	/// <summary>Instantiates a new instance of the SPExportObject class that provides identifiers ob both the object and its parent object, provides the object type, and specifies whether to exclude child objects.</summary>
	/// <param name="objId">Global unique identifier (guid) that identifies the object being exported.</param>
	/// <param name="objType">SharePoint type of the object being exported.</param>
	/// <param name="parentObjId">Global unique identifier (guid) that identifies the parent object of the object being exported.</param>
	/// <param name="excludeChildren">Specifies whether to exclude child objects of the export object; true if children are excluded. The default is false.</param>
	public SPExportObject(Guid objId, SPDeploymentObjectType objType, Guid parentObjId, bool excludeChildren)
		: base(objId, objType, parentObjId)
	{
		ExcludeChildren = excludeChildren;
	}

	/// <summary>Instantiates a new instance of the SPExportObject class that provides identifiers ob both the object and its parent object, provides the object type, and specifies whether to exclude child objects.</summary>
	/// <param name="objId">Global unique identifier (guid) that identifies the object being exported.</param>
	/// <param name="objType">SharePoint type of the object being exported.</param>
	/// <param name="parentObjId">Global unique identifier (guid) that identifies the parent object of the object being exported.</param>
	/// <param name="includeDescendants">Enumeration value that specifies whether to include no descendants (0), all descendants (1), or only descendants that represent content types (2).</param>
	public SPExportObject(Guid objId, SPDeploymentObjectType objType, Guid parentObjId, SPIncludeDescendants includeDescendants)
		: base(objId, objType, parentObjId)
	{
		IncludeDescendants = includeDescendants;
	}

	internal void Validate()
	{
		if (base.Id == Guid.Empty && string.IsNullOrEmpty(Url))
		{
			throw new SPException(SPResource.GetString("InvalidExportObjectUrl"));
		}
	}
}
