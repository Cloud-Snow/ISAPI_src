using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Ceres.ContentEngine.Util.Collections;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ManagedPropertyCollection : IEnumerable<ManagedProperty>, IEnumerable
{
	internal IDictionary<string, ManagedProperty> managedPropertiesDictionary;

	internal IDictionary<int, ManagedProperty> managedPropertiesIdDictionary;

	private Schema schema;

	internal bool isPopulated;

	internal Dictionary<string, IList<int>> aliasDictionary;

	internal List<Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias> aliases;

	/// <summary>Gets the specified managed property from the collection of managed properties.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object that represents the managed property.</returns>
	/// <param name="name">A string that specifies the managed property name.</param>
	public ManagedProperty this[string name]
	{
		get
		{
			if (managedPropertiesDictionary.ContainsKey(name))
			{
				return managedPropertiesDictionary[name];
			}
			if (aliasDictionary.ContainsKey(name))
			{
				foreach (int item in aliasDictionary[name])
				{
					ManagedProperty value = null;
					if (managedPropertiesIdDictionary.TryGetValue(item, out value))
					{
						return value;
					}
				}
				if (schema.SchemaSpecificManagedPropertiesOnly)
				{
					ManagedProperty managedProperty = new ManagedProperty(schema, 0, "FakePropertyForAlias", ManagedDataType.Text);
					managedProperty.pid = aliasDictionary[name][0];
					ManagedProperty managedProperty2 = managedProperty;
					managedProperty2.MarkAsBacked();
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose))
					{
						ULS.SendTraceTag(5001811u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Returning empty managed property with ID:[{0}] with Alias:[{1}] for schemaId {2}!", managedProperty2.PID, name, schema.GetSchemaIdForRead());
					}
					return managedProperty2;
				}
				throw new KeyNotFoundException($"Can not find managed property PID:[{aliasDictionary[name][0]}] for alias {name} for schemaId {schema.GetSchemaIdForRead()}!");
			}
			throw new KeyNotFoundException(name);
		}
	}

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer containing the number of <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> objects in the collection.</returns>
	public int Count => managedPropertiesDictionary.Count;

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase Database => schema.Database;

	internal ManagedProperty this[int pid]
	{
		get
		{
			if (managedPropertiesIdDictionary.ContainsKey(pid))
			{
				return managedPropertiesIdDictionary[pid];
			}
			throw new KeyNotFoundException(pid.ToString());
		}
	}

	internal List<Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias> Aliases
	{
		get
		{
			EnsurePopulated();
			return aliases;
		}
	}

	internal IInternalSearchServiceApplication SearchApplication
	{
		get
		{
			if (schema == null)
			{
				return null;
			}
			return schema.SearchApplication;
		}
	}

	public static IDictionary<TKey, ManagedProperty> CreateManagedPropertiesMap<TKey>(int levelCount, int propertyCount)
	{
		return CreateManagedPropertiesMap<TKey>(levelCount, propertyCount, null);
	}

	public static IDictionary<TKey, ManagedProperty> CreateManagedPropertiesMap<TKey>(int levelCount, IEqualityComparer<TKey> comparer)
	{
		return CreateManagedPropertiesMap(levelCount, 0, comparer);
	}

	public static IDictionary<TKey, ManagedProperty> CreateManagedPropertiesMap<TKey>(int levelCount, int propertyCount, IEqualityComparer<TKey> comparer)
	{
		propertyCount = Math.Max(0, propertyCount);
		if (levelCount <= 1)
		{
			return new Dictionary<TKey, ManagedProperty>(propertyCount, comparer);
		}
		int capacity = propertyCount / levelCount;
		return new TwoLevelDictionary<TKey, ManagedProperty>(levelCount, capacity, comparer);
	}

	/// <summary>Returns a Boolean value that indicates whether the collection of managed properties contains a specific <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object.</summary>
	/// <returns>true indicates the <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedPropertyCollection" /> class contains the specified <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" />; otherwise, false.</returns>
	/// <param name="name">A string that specifies the name of the managed property.</param>
	public bool Contains(string name)
	{
		if (!managedPropertiesDictionary.ContainsKey(name))
		{
			return aliasDictionary.ContainsKey(name);
		}
		return true;
	}

	public bool Contains(int pid)
	{
		return managedPropertiesIdDictionary.ContainsKey(pid);
	}

	/// <summary>Adds a new managed property to the managed property collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object that represents the managed property.</returns>
	/// <param name="name">A string that specifies the name for the managed property.</param>
	/// <param name="managedType">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedDataType" /> enumeration that specifies the data type for the managed property.</param>
	public ManagedProperty Create(string name, ManagedDataType managedType)
	{
		return CreateWithPid(name, managedType, -1);
	}

	internal ManagedProperty CreateInternal(string name, ManagedDataType managedType)
	{
		return CreateWithPidInternal(name, managedType, -1);
	}

	internal ManagedProperty CreateWithPid(string name, ManagedDataType managedType, int pid)
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		return CreateWithPidInternal(name, managedType, pid);
	}

	internal ManagedProperty CreateWithPidInternal(string name, ManagedDataType managedType, int pid)
	{
		if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(name, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong | Microsoft.Office.Server.Search.StringRestrictions.MustAvoidRestrictedCharacters, Schema.MaxCharactersInName, out var message))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectInvalidName_FormatMessage), new object[3]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Name),
				name,
				message
			});
			ULS.SendTraceTag(1966679u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidNameException(message);
		}
		if (Microsoft.Office.Server.Search.DataVerification.IsOutOfRange((int)managedType, 1, 7, out message))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), name, "Type", managedType, message);
			ULS.SendTraceTag(1966680u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidPropertyTypeException(message);
		}
		if (managedPropertiesDictionary.ContainsKey(name))
		{
			string text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateNameException_FormatMessage), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.A_ManagedProperty_Name), name);
			ULS.SendTraceTag(1668194u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
			throw new InvalidNameException(text);
		}
		if (aliasDictionary.ContainsKey(name))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateNameException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.An_Alias_Name),
				name
			});
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectInvalidName_FormatMessage), new object[3]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Name),
				name,
				message
			});
			ULS.SendTraceTag(2168338u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidNameException(message);
		}
		ManagedProperty managedProperty = new ManagedProperty(schema, schema.GetSchemaIdForWrite(), name, managedType);
		managedProperty.pid = pid;
		Database.AddManagedProperty(managedProperty);
		managedProperty.MarkAsBacked();
		managedPropertiesDictionary.Add(managedProperty.name, managedProperty);
		managedPropertiesIdDictionary.Add(managedProperty.pid, managedProperty);
		if (!schema.IsCentralAdmin)
		{
			int num = managedPropertiesDictionary.Values.Count((ManagedProperty x) => schema.IsSchema(x.schemaId));
			if (num > 1000)
			{
				ULS.SendTraceTag(2484234u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The schema with id {0} defines {1} managed properties. This exceeds the supported limit of {2}.", schema.GetSchemaIdForRead(), num, 1000);
			}
		}
		return managedProperty;
	}

	public ManagedProperty CreateCrawlMonProperty()
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
		if (managedPropertiesIdDictionary.ContainsKey(2147418081))
		{
			return managedPropertiesIdDictionary[2147418081];
		}
		ManagedProperty managedProperty = CreateWithPid("CrawlMonProperty", ManagedDataType.Text, 2147418081);
		managedProperty.FullTextQueriable = false;
		managedProperty.Retrievable = true;
		managedProperty.HasMultipleValues = false;
		managedProperty.IsInDocProps = false;
		managedProperty.MaxCharactersInPropertyStoreIndex = 0;
		managedProperty.MaxCharactersInPropertyStoreNonIndex = 0;
		managedProperty.IncludeInAlertSignature = false;
		managedProperty.SafeForAnonymous = false;
		managedProperty.PutInPropertyBlob = true;
		managedProperty.QueryPropertyBlob = true;
		managedProperty.Update();
		return managedProperty;
	}

	/// <summary>Returns an enumerator that iterates through the managed properties in the collection.</summary>
	/// <returns>An IEnumerator object that can be used to iterate through the collection.</returns>
	public IEnumerator<ManagedProperty> GetEnumerator()
	{
		return new Microsoft.Office.Server.Search.Administration.ManagedPropertiesEnumerator(this);
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	internal ManagedPropertyCollection(Schema schemaToUse)
	{
		managedPropertiesDictionary = CreateManagedPropertiesMap<string>(1, 0);
		managedPropertiesIdDictionary = CreateManagedPropertiesMap<int>(1, 0);
		aliasDictionary = new Dictionary<string, IList<int>>();
		schema = schemaToUse;
		Populate();
	}

	internal IEnumerator<KeyValuePair<string, ManagedProperty>> GetEnumeratorInternal()
	{
		EnsurePopulated();
		return managedPropertiesDictionary.GetEnumerator();
	}

	internal void Remove(ManagedProperty managedProperty)
	{
		managedPropertiesDictionary.Remove(managedProperty.name);
	}

	private void EnsurePopulated()
	{
		if (!isPopulated)
		{
			Populate();
		}
	}

	private void Populate()
	{
		if (schema == null)
		{
			return;
		}
		managedPropertiesDictionary = Database.GetManagedProperties(schema);
		managedPropertiesIdDictionary = CreateManagedPropertiesMap<int>(schema.ManagedPropertiesFirstLevelCount, managedPropertiesDictionary.Count);
		foreach (ManagedProperty value2 in managedPropertiesDictionary.Values)
		{
			managedPropertiesIdDictionary.Add(value2.PID, value2);
		}
		aliases = Database.GetAllAliases(schema.GetSchemaIdForRead());
		foreach (Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias alias in aliases)
		{
			if (!aliasDictionary.TryGetValue(alias.Name, out var value))
			{
				value = new List<int>();
				aliasDictionary[alias.Name] = value;
			}
			value.Add(alias.ManagedPropertyPID);
		}
		isPopulated = true;
	}
}
