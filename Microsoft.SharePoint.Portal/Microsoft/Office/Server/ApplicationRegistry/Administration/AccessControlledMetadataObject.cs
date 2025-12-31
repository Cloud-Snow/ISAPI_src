using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>Represents a Business Data Catalog metadata object whose access can be controlled by permissions. All 13 administration metadata objects and ApplicationRegistry inherit from this class and therefore can be controlled by permissions. This class cannot be instantiated.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class AccessControlledMetadataObject : MetadataObject
{
	/// <summary>This constructor supports the MOSS infrastructure and is not intended to be used directly from your code. </summary>
	/// <param name="id">The ID of the metadata object.</param>
	/// <param name="name">The name of the metadata object.</param>
	/// <param name="isCached">true if cached; otherwise, false.</param>
	/// <param name="version">A version number.</param>
	protected AccessControlledMetadataObject(uint id, string name, bool isCached, int version)
		: base(id, name, isCached, version)
	{
	}

	/// <summary>A virtual method that is designed to return the list of access control entries (ACEs) associated with the metadata object registered in the Business Data Catalog. </summary>
	/// <returns>A list of ACEs associated with the metadata object.</returns>
	public virtual IAccessControlList GetAccessControlList()
	{
		IAccessControlList accessControlList = GetNearestIndividuallySecurableMetadataObjectAncestor().GetAccessControlList();
		if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
		{
			PortalLog.LogStringTag(925986166u, ULSCat.msoulscat_SPS_BusinessData, "AccessControlledMetadataObject with Id " + base.Id + " GetAcl() is returning ACL:");
			foreach (IAccessControlEntry item in accessControlList)
			{
				PortalLog.LogStringTag(925986167u, ULSCat.msoulscat_SPS_BusinessData, item.IdentityName + " has " + item.Rights);
			}
		}
		return accessControlList;
	}

	/// <summary>Extends the implementation of the Update method inherited from the base class, MetadataObject. Updates a metadata object and commits any changes to its fields to the database.</summary>
	public override void Update()
	{
		if (!GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(GetAccessControlList(), GetType(), base.Name);
		}
	}

	/// <summary>Extends the implementation of the Delete method inherited from the base class, MetadataObject. Deletes this metadata object.</summary>
	public override void Delete()
	{
		if (!GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(GetAccessControlList(), GetType(), base.Name);
		}
	}

	/// <summary>An abstract method that is designed to return the nearest individually securable ancestor.</summary>
	/// <returns>An individually securable metadata object.</returns>
	protected abstract IndividuallySecurableMetadataObject GetNearestIndividuallySecurableMetadataObjectAncestor();

	/// <summary>Writes the XML fragment containing security information.</summary>
	/// <param name="xmlWriter">The XML fragment to be written.</param>
	/// <param name="packageContents">Should be PackageContents.Permissions.</param>
	public virtual void WriteXmlSecurity(XmlWriter xmlWriter, PackageContents packageContents)
	{
	}
}
