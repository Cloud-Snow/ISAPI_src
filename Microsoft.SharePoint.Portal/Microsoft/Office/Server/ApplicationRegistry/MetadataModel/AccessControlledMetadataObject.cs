using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a Business Data Catalog metadata object whose access can be controlled by permissions. All 13 metadata objects and ApplicationRegistry inherit from this class and therefore, can be controlled by permissions. This class cannot be instantiated.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class AccessControlledMetadataObject : MetadataObject
{
	public const string AllowAnonymousExecutePropertyName = "AllowAnonymousExecute";

	private static IAccessControlListMaterializer accessControlListMaterializer = MaterializerFactory.CreateAccessControlListMaterializer();

	private IAccessControlList acl;

	private object syncRoot = new object();

	private uint aclCacheInvalidationStamp;

	protected AccessControlledMetadataObject()
	{
	}

	internal virtual IAccessControlList GetAccessControlList()
	{
		if (acl == null || aclCacheInvalidationStamp != accessControlListMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot)
			{
				if (acl == null || aclCacheInvalidationStamp != accessControlListMaterializer.CacheInvalidationStamp)
				{
					acl = accessControlListMaterializer.GetAccessControlListForObject(base.Id, GetType());
					aclCacheInvalidationStamp = accessControlListMaterializer.CacheInvalidationStamp;
					if (acl is BdcAccessControlList bdcAccessControlList)
					{
						NamedPropertyDictionary namedPropertyDictionary = GetProperties();
						if (namedPropertyDictionary.TryGetValue("AllowAnonymousExecute", out var value) && value is bool && (bool)value)
						{
							bdcAccessControlList.AnonymousRights = BdcRights.Execute;
						}
					}
				}
			}
		}
		return acl;
	}
}
