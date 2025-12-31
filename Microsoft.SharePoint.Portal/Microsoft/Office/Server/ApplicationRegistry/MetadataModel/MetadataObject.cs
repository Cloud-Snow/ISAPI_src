using System;
using System.Collections;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents the abstract base class of the 13 metadata objects in the Business Data Catalog. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class MetadataObject
{
	internal const int NameFieldMaxLength = 250;

	internal const string IdFieldName = "id";

	internal const string NameFieldName = "name";

	internal const string IsCachedFieldName = "isCached";

	private static IPropertyMaterializer propertyMaterializer = MaterializerFactory.CreatePropertyMaterializer();

	private static ILocalizedNameMaterializer localizedNameMaterializer = MaterializerFactory.CreateLocalizedNameMaterializer();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint id;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private string name;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private bool isCached;

	private object syncRoot;

	private NamedPropertyDictionary properties;

	private uint propertyCacheInvalidationStamp;

	private IDictionary localizedNameLcidDictionary;

	/// <summary>Gets the unique ID of each metadata object.</summary>
	/// <returns>An int ID.</returns>
	public uint Id => id;

	/// <summary>Gets the name of the metadata object.</summary>
	/// <returns>The name of the metadata object.</returns>
	public string Name => name;

	/// <summary>Determines whether the metadata object is cached or not.</summary>
	/// <returns>true if cached; otherwise, false.</returns>
	public bool IsCached => isCached;

	internal MetadataObject()
	{
		Initialize();
	}

	/// <summary>Gets the properties associated with the metadata object.</summary>
	/// <returns>A list of properties.</returns>
	public virtual NamedPropertyDictionary GetProperties()
	{
		if (properties == null || propertyCacheInvalidationStamp != propertyMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot)
			{
				if (properties == null || propertyCacheInvalidationStamp != propertyMaterializer.CacheInvalidationStamp)
				{
					properties = propertyMaterializer.GetPropertiesForObject(Id);
					propertyCacheInvalidationStamp = propertyMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return properties;
	}

	/// <summary>Gets the default display name of the metadata object.</summary>
	/// <returns>The default display name.</returns>
	public virtual string GetDefaultDisplayName()
	{
		IDictionary localizedNames = GetLocalizedNames();
		if (localizedNames.Contains(0))
		{
			return (string)localizedNames[0];
		}
		return Name;
	}

	/// <summary>Determines whether the metadata object contains a localized display name.</summary>
	/// <returns>true if the metadata object contains a localized display name; otherwise, false.</returns>
	public virtual bool ContainsLocalizedDisplayName()
	{
		if (Thread.CurrentThread.CurrentUICulture == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataObject_CannotDetermineCurrentUICulture)));
		}
		IDictionary localizedNames = GetLocalizedNames();
		int lCID = Thread.CurrentThread.CurrentUICulture.LCID;
		return localizedNames.Contains(lCID);
	}

	/// <summary>Gets the localized display name of the metadata object.</summary>
	/// <returns>The localized display name.</returns>
	public virtual string GetLocalizedDisplayName()
	{
		if (Thread.CurrentThread.CurrentUICulture == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataObject_CannotDetermineCurrentUICulture)));
		}
		IDictionary localizedNames = GetLocalizedNames();
		string text = null;
		int lCID = Thread.CurrentThread.CurrentUICulture.LCID;
		if (localizedNames.Contains(lCID))
		{
			return (string)localizedNames[Thread.CurrentThread.CurrentUICulture.LCID];
		}
		throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_MetadataObject_cs0), new object[2] { Id, lCID }), this, "LocalizedNames");
	}

	internal virtual IDictionary GetLocalizedNames()
	{
		if (localizedNameLcidDictionary == null)
		{
			lock (syncRoot)
			{
				if (localizedNameLcidDictionary == null)
				{
					localizedNameLcidDictionary = localizedNameMaterializer.GetLocalizedNamesForObject(Id);
				}
			}
		}
		return localizedNameLcidDictionary;
	}

	/// <summary>Initializes a metadata object.</summary>
	protected void Initialize()
	{
		id = 0u;
		name = "";
		isCached = true;
		syncRoot = new object();
		properties = null;
		propertyCacheInvalidationStamp = 2147483647u;
		localizedNameLcidDictionary = null;
	}
}
