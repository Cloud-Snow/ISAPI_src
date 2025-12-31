using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Serves as the base class for the <see cref="T:Microsoft.SharePoint.Deployment.SPExportObject" /> and <see cref="T:Microsoft.SharePoint.Deployment.SPImportObject" /> classes.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPDeploymentObject
{
	private Guid m_Id;

	private SPDeploymentObjectType m_type;

	private Guid m_parentId;

	/// <summary>Gets or sets the unique identifier (GUID) of the deployment object.</summary>
	/// <returns>Returns the GUID of a deployment object.</returns>
	[XmlAttribute(AttributeName = "Id")]
	public Guid Id
	{
		get
		{
			return m_Id;
		}
		set
		{
			m_Id = value;
		}
	}

	/// <summary>Gets or sets the data type for the deployment object by specifying a value in the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObjectType" /> enumeration.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObjectType" /> enumeration value.</returns>
	[XmlAttribute(AttributeName = "Type")]
	public SPDeploymentObjectType Type
	{
		get
		{
			return m_type;
		}
		set
		{
			if (value < SPDeploymentObjectType.Site || value > SPDeploymentObjectType.Alert)
			{
				throw new InvalidEnumArgumentException();
			}
			m_type = value;
		}
	}

	/// <summary>Gets or sets the unique identifier (GUID) of the parent object of the specified deployment object.</summary>
	/// <returns>Returns the object GUID.</returns>
	[XmlAttribute(AttributeName = "ParentId")]
	public Guid ParentId
	{
		get
		{
			return m_parentId;
		}
		set
		{
			m_parentId = value;
		}
	}

	internal SPDeploymentObject()
	{
	}

	internal SPDeploymentObject(Guid objId, SPDeploymentObjectType objType, Guid parentObjId)
	{
		Id = objId;
		Type = objType;
		ParentId = parentObjId;
	}
}
