using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a managed property in the Enterprise Search metadata property schema.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ManagedProperty
{
	private const int maxSortedSqlColumnWChars = 2097152;

	internal const int maxPropertyBlobWChars = 2097152;

	internal int pid;

	internal string name;

	internal string description;

	internal ManagedDataType managedType;

	internal int schemaId;

	internal bool searchable;

	internal bool retrievable;

	internal bool enabledForScoping;

	internal bool queryable;

	internal bool respectPriority;

	internal bool removeDuplicates;

	internal bool noDelete;

	internal bool noMap;

	internal bool isReadOnly;

	internal bool hasMultipleValues;

	internal bool overrideHasMultipleValues;

	internal bool noWordBreaker;

	internal bool isNameNormalized;

	internal bool includeInAlertSignature;

	internal bool safeForAnonymous;

	internal bool nicknameExpansion;

	internal bool mapped;

	internal bool pronunciation;

	internal int maxIndexedStringChars;

	internal int maxRetrievedChars;

	internal int decimalPlaces;

	internal bool refinable;

	internal RefinerConfiguration refinerConfiguration;

	internal bool sortable;

	internal SortableType sortableType;

	internal string fullTextIndex;

	internal short context;

	internal string updateGroup;

	internal string extraProperties;

	internal bool tokenNormalization;

	internal int maxNumberOfValues;

	internal int resultFallback;

	internal int entityExtractorBitMapMask;

	internal int entityExtractorBitMap;

	internal int indexOptions;

	internal bool hasOverride;

	internal bool aliasesOverridden;

	internal bool mappingsOverridden;

	internal bool urlNormalization;

	internal bool hidden;

	private Schema schema;

	private bool isPopulated;

	private bool isChanged;

	private bool isBacked;

	private bool isOverrideChanged;

	/// <summary>Gets the unique ID of a managed property in the search schema.</summary>
	/// <returns>A string containing the managed property ID. </returns>
	public string ID
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return name;
		}
	}

	/// <summary>Gets the property ID (PID) of a managed property in the search schema. </summary>
	/// <returns>A 32-bit integer that identifies the managed property.</returns>
	public int PID
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return pid;
		}
	}

	public bool SystemDefined
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return IsSystemPid(PID);
		}
	}

	/// <summary>Gets or sets the name of a managed property.</summary>
	/// <returns>A string specifying the name for the managed property. </returns>
	public string Name
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return name;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(value, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong | Microsoft.Office.Server.Search.StringRestrictions.MustAvoidRestrictedCharacters, Schema.MaxCharactersInName, out var message))
			{
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectInvalidName_FormatMessage), new object[3]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Name),
					value,
					message
				});
				ULS.SendTraceTag(1966672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
				throw new InvalidNameException(message);
			}
			if (value != name)
			{
				ThrowIfReadOnly();
				ThrowIfNoMap();
				ThrowIfNoDelete();
				isChanged = true;
				name = value;
			}
		}
	}

	[Obsolete("This property is deprecated.")]
	public string SplitStringCharacters
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool SplitStringOnSpace
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets a text description for a managed property.</summary>
	/// <returns>A string that specifies a description for a managed property.</returns>
	public string Description
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return description;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(value, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Schema.MaxCharactersInDescription, out var message))
			{
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, "Description", value, message);
				ULS.SendTraceTag(1966673u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
				throw new InvalidManagedPropertyValue(message);
			}
			if (value != description)
			{
				ThrowIfReadOnly();
				isChanged = true;
				description = value;
			}
		}
	}

	/// <summary>Gets the data type of a managed property.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedType" /> enumeration value.</returns>
	public ManagedDataType ManagedType
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return managedType;
		}
	}

	public bool Searchable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return searchable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != searchable)
			{
				isChanged = true;
				searchable = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether a managed property can be used in Enterprise Search SQL queries.</summary>
	/// <returns>true if the managed property can be used in the CONTAINS Predicate in Enterprise Search SQL Syntax or FREETEXT Predicate in Enterprise Search SQL Syntax predicate; otherwise, false.</returns>
	[Obsolete("Use Searchable instead")]
	public bool FullTextQueriable
	{
		get
		{
			return Searchable;
		}
		set
		{
			Searchable = value;
		}
	}

	public bool Queryable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return queryable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != queryable)
			{
				isChanged = true;
				queryable = value;
				if (!value)
				{
					Refinable = false;
				}
			}
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether a managed property value is retrievable. </summary>
	/// <returns>true if the managed property value is retrievable; otherwise, false.</returns>
	public bool Retrievable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return retrievable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != retrievable)
			{
				isChanged = true;
				retrievable = value;
			}
		}
	}

	public bool Refinable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return refinable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != refinable)
			{
				isChanged = true;
				refinable = value;
				if (value)
				{
					Queryable = true;
				}
			}
		}
	}

	public bool Sortable
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return sortable;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != sortable)
			{
				isChanged = true;
				sortable = value;
			}
		}
	}

	public string FullTextIndex
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return fullTextIndex;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(value, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong | Microsoft.Office.Server.Search.StringRestrictions.MustAvoidRestrictedCharacters, Schema.MaxCharactersInName, out var message))
			{
				message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, "FullTextIndex", value, message);
				ULS.SendTraceTag(1966674u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
				throw new InvalidManagedPropertyValue(message);
			}
			if (string.IsNullOrEmpty(value))
			{
				value = null;
			}
			if (value != fullTextIndex)
			{
				isChanged = true;
				fullTextIndex = value;
			}
		}
	}

	public short Context
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return context;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != context)
			{
				isChanged = true;
				context = value;
			}
		}
	}

	public RefinerConfiguration RefinerConfiguration
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (!refinable)
			{
				return null;
			}
			if (refinerConfiguration == null)
			{
				refinerConfiguration = new RefinerConfiguration(this);
			}
			return refinerConfiguration;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (!refinable)
			{
				string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_RefinerConfigurationException), new object[1] { Name });
				throw new InvalidManagedPropertyValue(message);
			}
			if (value != refinerConfiguration)
			{
				isChanged = true;
				refinerConfiguration = value;
			}
		}
	}

	public SortableType SortableType
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return sortableType;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != sortableType)
			{
				isChanged = true;
				sortableType = value;
			}
		}
	}

	public bool UseAAMMapping
	{
		get
		{
			return mapped;
		}
		set
		{
			if (mapped != value)
			{
				isChanged = true;
				mapped = value;
			}
		}
	}

	/// <summary>Gets a Boolean value indicating a whether a crawled property can be mapped to the managed property.</summary>
	/// <returns>For information about mapping crawled properties to managed properties, see Managing Metadata.</returns>
	public bool MappingDisallowed
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return noMap;
		}
	}

	/// <summary>Gets a Boolean value indicating whether a managed property can be deleted.</summary>
	/// <returns>true if the managed property can be deleted; otherwise, false.</returns>
	public bool DeleteDisallowed
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (!noDelete)
			{
				return !schema.IsSchema(schemaId);
			}
			return true;
		}
	}

	public bool IsReadOnly
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return isReadOnly;
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool QueryIndependentRankCustomizationDisallowed => false;

	/// <summary>Gets or sets a Boolean value indicating whether a managed property can be used in search scopes.</summary>
	/// <returns>true if the managed property can be used to define search scopes; otherwise, false. </returns>
	public bool EnabledForScoping
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return enabledForScoping;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != enabledForScoping)
			{
				isChanged = true;
				enabledForScoping = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether the managed property is name normalized (converted to the full name).</summary>
	/// <returns>true if the managed property value is converted to the full name; otherwise, false.</returns>
	public bool NameNormalized
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return isNameNormalized;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != isNameNormalized)
			{
				isChanged = true;
				isNameNormalized = value;
			}
		}
	}

	public bool RespectPriority
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return respectPriority;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value == respectPriority)
			{
				return;
			}
			ThrowIfNoMap();
			isChanged = true;
			if (!overrideHasMultipleValues)
			{
				MappingCollection mappings = schema.Database.GetMappings(this);
				if (PotentiallyHasMultipleValues(mappings))
				{
					hasMultipleValues = true;
				}
				else
				{
					hasMultipleValues = false;
				}
			}
			respectPriority = value;
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether the managed property receives multiple values if there are duplicates.</summary>
	/// <returns>true if the managed property value does not receive multiple values for duplicates; otherwise, false.</returns>
	public bool RemoveDuplicates
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return removeDuplicates;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != removeDuplicates)
			{
				isChanged = true;
				removeDuplicates = value;
			}
		}
	}

	/// <summary>Gets a Boolean value indicating whether a managed property contains multiple values.</summary>
	/// <returns>true if the managed property contains multiple values; otherwise, false.</returns>
	public bool HasMultipleValues
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return hasMultipleValues;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != hasMultipleValues)
			{
				isChanged = true;
				hasMultipleValues = value;
			}
			overrideHasMultipleValues = true;
		}
	}

	public bool OverrideValueOfHasMultipleValues
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return overrideHasMultipleValues;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != overrideHasMultipleValues)
			{
				isChanged = true;
			}
			if (!value && overrideHasMultipleValues)
			{
				MappingCollection mappings = schema.Database.GetMappings(this);
				if (PotentiallyHasMultipleValues(mappings))
				{
					hasMultipleValues = true;
				}
				else
				{
					hasMultipleValues = false;
				}
			}
			overrideHasMultipleValues = value;
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool IsInDocProps
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool IncludeInMd5
	{
		get
		{
			return IncludeInAlertSignature;
		}
		set
		{
			IncludeInAlertSignature = value;
		}
	}

	public bool IncludeInAlertSignature
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return includeInAlertSignature;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != includeInAlertSignature)
			{
				isChanged = true;
				includeInAlertSignature = value;
			}
		}
	}

	public bool SafeForAnonymous
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return safeForAnonymous;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != safeForAnonymous)
			{
				isChanged = true;
				safeForAnonymous = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether values for this managed property go through a word breaker.</summary>
	/// <returns>true if values for the managed property do not go through a word breaker; otherwise, false.</returns>
	public bool NoWordBreaker
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return noWordBreaker;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != noWordBreaker)
			{
				isChanged = true;
				noWordBreaker = value;
			}
		}
	}

	public int EntityExtractorBitMap
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return entityExtractorBitMap;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != entityExtractorBitMap)
			{
				if (schema.IsSchema(schemaId))
				{
					isChanged = true;
				}
				else
				{
					isOverrideChanged = true;
					entityExtractorBitMapMask |= entityExtractorBitMap ^ value;
				}
				entityExtractorBitMap = value;
			}
		}
	}

	public int IndexOptions
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return indexOptions;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != indexOptions && schema.IsSchema(schemaId))
			{
				isChanged = true;
				indexOptions = value;
			}
		}
	}

	public bool IndexOptionsNoPrefix
	{
		get
		{
			return (IndexOptions & 1) > 0;
		}
		set
		{
			if (value)
			{
				IndexOptions |= 1;
			}
			else
			{
				IndexOptions &= -2;
			}
		}
	}

	public bool IndexOptionsNoPositions
	{
		get
		{
			return (IndexOptions & 2) > 0;
		}
		set
		{
			if (value)
			{
				IndexOptions |= 2;
			}
			else
			{
				IndexOptions &= -3;
			}
		}
	}

	[Obsolete("This property is deprecated.")]
	public short UserFlags
	{
		get
		{
			return 0;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets the weight setting for a managed property.</summary>
	/// <returns>A double-precision, floating-point number that specifies the weight value for a managed property in the search schema.</returns>
	[Obsolete("This property is deprecated. It does not take effect on ranking, please use RankingModel class.")]
	public float Weight
	{
		get
		{
			return 0f;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated. It does not take effect on ranking, please use RankingModel class.")]
	public float LengthNormalization
	{
		get
		{
			return 0f;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool EnabledForQueryIndependentRank
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public uint DefaultForQueryIndependentRank
	{
		get
		{
			return 0u;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool IsInFixedColumnOptimizedResults
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool RetrievableForResultsOnly => false;

	[Obsolete("This property is deprecated.")]
	public bool PutInPropertyBlob
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Obsolete("This property is deprecated.")]
	public bool QueryPropertyBlob
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	public bool UsePronunciationString
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return pronunciation;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != pronunciation)
			{
				isChanged = true;
				pronunciation = value;
			}
		}
	}

	public int MaxCharactersInPropertyStoreIndex
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return maxIndexedStringChars;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != maxIndexedStringChars)
			{
				if (Microsoft.Office.Server.Search.DataVerification.IsOutOfRange(value, 0, 2097152, out var message))
				{
					message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, "MaxCharactersInPropertyStoreIndex", value, message);
					ULS.SendTraceTag(1966677u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
					throw new InvalidManagedPropertyValue(message);
				}
				isChanged = true;
				maxIndexedStringChars = value;
			}
		}
	}

	[Obsolete("This property is deprecated.")]
	public int MaxCharactersInPropertyStoreNonIndex
	{
		get
		{
			return 0;
		}
		set
		{
		}
	}

	public bool EqualityMatchOnly
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			if (maxIndexedStringChars == 0)
			{
				return enabledForScoping;
			}
			return false;
		}
	}

	public int MaxCharactersInPropertyStoreForRetrieval
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return maxRetrievedChars;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != maxRetrievedChars)
			{
				if (Microsoft.Office.Server.Search.DataVerification.IsOutOfRange(value, 0, 2097152, out var message))
				{
					message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, "MaxCharactersInPropertyStoreForRetrieval PutInPropertyBlob", value, message);
					ULS.SendTraceTag(1966678u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
					throw new InvalidManagedPropertyValue(message);
				}
				isChanged = true;
				maxRetrievedChars = value;
			}
		}
	}

	public int DecimalPlaces
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return decimalPlaces;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != decimalPlaces)
			{
				isChanged = true;
				decimalPlaces = value;
			}
		}
	}

	public string UpdateGroup
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return updateGroup;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != updateGroup)
			{
				isChanged = true;
				updateGroup = value;
			}
		}
	}

	public string ExtraProperties
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return extraProperties;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != extraProperties)
			{
				if (schema.IsSchema(schemaId))
				{
					isChanged = true;
				}
				else
				{
					isOverrideChanged = true;
				}
				extraProperties = value;
			}
		}
	}

	public bool NicknameExpansion
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return nicknameExpansion;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != nicknameExpansion)
			{
				isChanged = true;
				nicknameExpansion = value;
			}
		}
	}

	public bool TokenNormalization
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return tokenNormalization;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != tokenNormalization)
			{
				if (schema.IsSchema(schemaId))
				{
					isChanged = true;
				}
				else
				{
					isOverrideChanged = true;
				}
				tokenNormalization = value;
			}
		}
	}

	public int MaxNumberOfValues
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return maxNumberOfValues;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != maxNumberOfValues)
			{
				isChanged = true;
				maxNumberOfValues = value;
			}
		}
	}

	public int ResultFallback
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return resultFallback;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != resultFallback)
			{
				isChanged = true;
				resultFallback = value;
			}
		}
	}

	public bool URLNormalization
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return urlNormalization;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != urlNormalization)
			{
				isChanged = true;
				urlNormalization = value;
			}
		}
	}

	public bool AliasesOverridden
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return aliasesOverridden;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfReadOnly();
			if (value != aliasesOverridden)
			{
				isOverrideChanged = true;
				aliasesOverridden = value;
			}
		}
	}

	public bool MappingsOverridden
	{
		get
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			return mappingsOverridden;
		}
		set
		{
			ThrowIfNotBacked();
			EnsurePopulated();
			ThrowIfNoMap();
			if (value && schema.IsCentralAdmin)
			{
				throw new PropertyCannotHaveMappingsException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotHaveMappingsMessage));
			}
			if (value != mappingsOverridden)
			{
				isOverrideChanged = true;
				mappingsOverridden = value;
			}
		}
	}

	internal Microsoft.Office.Server.Search.Administration.ISchemaDatabase Database => schema.Database;

	internal Schema Schema => schema;

	internal bool Hidden => hidden;

	public bool IsBacked => isBacked;

	public static bool IsSystemPid(int pid)
	{
		if (pid > 999)
		{
			return pid >= 1000000000;
		}
		return true;
	}

	/// <summary>Returns a string that represents the <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object.</summary>
	/// <returns>A string that represents the <see cref="T:Microsoft.Office.Server.Search.Administration.ManagedProperty" /> object.</returns>
	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "ManagedProperty PID 0x{0}, {1}, {2} {3}", pid.ToString("x"), name, managedType.ToString(), description);
	}

	/// <summary>Gets the collection of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> objects mapped to a managed property.</summary>
	/// <returns>A collection of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> objects.</returns>
	/// <param name="resultsCount">A 32-bit integer that indicates the number of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawledProperty" /> objects to return.</param>
	public List<CrawledProperty> GetMappedCrawledProperties(int resultsCount)
	{
		return schema.Database.GetMappedCrawledProperties(this, resultsCount);
	}

	/// <summary>Gets the collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> objects for a managed property.</summary>
	/// <returns>A collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> objects. </returns>
	public MappingCollection GetMappings()
	{
		ThrowIfNotBacked();
		EnsurePopulated();
		return schema.Database.GetMappings(this);
	}

	/// <summary>Sets the collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> objects for a managed property.</summary>
	/// <param name="mappings">A <see cref="T:Microsoft.Office.Server.Search.Administration.MappingCollection" /> object containing the <see cref="T:Microsoft.Office.Server.Search.Administration.Mapping" /> objects for the managed property.</param>
	public void SetMappings(MappingCollection mappings)
	{
		SecurityCheckForWriters();
		SetMappingsInternal(mappings);
	}

	internal void SetMappingsInternal(MappingCollection mappings)
	{
		ThrowIfNotBacked();
		EnsurePopulated();
		ThrowIfNoMap();
		if (!schema.IsSchema(schemaId) && !MappingsOverridden)
		{
			throw new PropertyCannotHaveMappingsException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MustSetOverrideMappingsMessage));
		}
		if (mappings == null || mappings.Count == 0)
		{
			DeleteAllMappings(checkSecurity: false);
			return;
		}
		if (mappings.Count > 100)
		{
			ULS.SendTraceTag(2484232u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Managed property with name {0} has {1} mappings in the schema {2}. This exceeds the limit of {3}.", Name, mappings.Count, schema.GetSchemaIdForRead(), 100);
		}
		if (schema.IsSchema(schemaId) && !overrideHasMultipleValues)
		{
			if (PotentiallyHasMultipleValues(mappings))
			{
				FixHasMultipleValues(hasMultipleValues: true);
			}
			else
			{
				FixHasMultipleValues(hasMultipleValues: false);
			}
		}
		schema.Database.DeleteAllPendingMappingsForManagedProperty(this, schema.GetSchemaIdForWrite());
		schema.Database.SetMappingsPending(this, mappings, schema.GetSchemaIdForWrite());
		schema.Database.SetMappingsCommit(this, schema.GetSchemaIdForWrite());
		foreach (Mapping mapping in mappings)
		{
			int count = schema.Database.GetMappingsForCrawledProperty(schema, schema.Database.GetCrawledProperty(schema, mapping.CrawledPropset, mapping.CrawledPropertyName)).Count;
			if (count > 10)
			{
				ULS.SendTraceTag(2484233u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Crawled property with name {0} in property set {1} has {2} mappings in the schema {3}. This exceeds the limit of {4}.", mapping.CrawledPropertyName, mapping.CrawledPropset, count, schema.GetSchemaIdForRead(), 10);
			}
		}
	}

	/// <summary>Deletes all mappings for a managed property.</summary>
	public void DeleteAllMappings()
	{
		DeleteAllMappings(checkSecurity: true);
	}

	internal void DeleteAllMappings(bool checkSecurity)
	{
		if (checkSecurity)
		{
			SecurityCheckForWriters();
		}
		ThrowIfNoMap();
		if (!schema.IsSchemaWithoutModifications)
		{
			if (schema.IsSchema(schemaId) && !overrideHasMultipleValues)
			{
				FixHasMultipleValues(hasMultipleValues: false);
			}
			schema.Database.DeleteAllMappingsForManagedProperty(this, schema.GetSchemaIdForWrite());
		}
	}

	/// <summary>Returns a collection of sample values for the managed property. </summary>
	/// <returns>An enumerator to iterate through the collection of sample values for the managed property.</returns>
	/// <param name="sampleCount">A 32-bit integer that indicates the number of sample values to return.</param>
	[Obsolete("Use Query API for this purpose")]
	public IEnumerable GetSamples(int sampleCount)
	{
		return new List<string>();
	}

	/// <summary>Gets the number of documents found with the managed property.</summary>
	/// <returns>A 32-bit integer that indicates the number of documents found.</returns>
	/// <param name="exceedsLimit">A Boolean value indicating whether to return a number greater than 1000 for the return value.</param>
	[Obsolete("Use Query API for this purpose")]
	public int GetDocumentsFound(ref bool exceedsLimit)
	{
		return 0;
	}

	/// <summary>Deletes the managed property from the search schema.</summary>
	public void Delete()
	{
		SecurityCheckForWriters();
		ThrowIfNotBacked();
		SecurityCheckForTenant();
		ThrowIfReadOnly();
		ThrowIfNoDelete();
		SearchObjectOwner searchObjectOwner = Schema.Owner;
		if (searchObjectOwner == null)
		{
			searchObjectOwner = new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty);
		}
		RankingManager rankingManager = new Ranking((SearchServiceApplication)Schema.SearchApplication, RankingFilter.AllInScope, searchObjectOwner);
		foreach (RankingModel rankingModel in rankingManager.RankingModels)
		{
			if (rankingModel.IsPropertyReferencedByModel(pid))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RankingModel_PropertyReferenced_Message), new object[2] { pid, rankingModel.ID }));
			}
		}
		Database.DropManagedProperty(this);
		isBacked = false;
		schema.AllManagedProperties.Remove(this);
	}

	/// <summary>Updates the Shared Service Provider's search schema with changes made to the managed property.</summary>
	public void Update()
	{
		SecurityCheckForWriters();
		UpdateInternal(checkSecurity: true);
	}

	internal void UpdateInternal(bool checkSecurity)
	{
		ThrowIfNotBacked();
		if (isChanged)
		{
			if (checkSecurity)
			{
				SecurityCheckForTenant();
			}
			Database.UpdateManagedProperty(this);
			isChanged = false;
		}
		if (isOverrideChanged)
		{
			Database.UpdateManagedPropertyOverride(this, hasOverride);
			isOverrideChanged = false;
			hasOverride = true;
		}
	}

	/// <param name="aliasName">A string that contains the alias name.</param>
	public void AddAlias(string aliasName)
	{
		SecurityCheckForWriters();
		ThrowIfNotBacked();
		EnsurePopulated();
		string text;
		if (schema.GetAllAliases().Any((Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias x) => x.Name.Equals(aliasName, StringComparison.OrdinalIgnoreCase)))
		{
			text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateNameException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.An_Alias_Name),
				aliasName
			});
			text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Alias_Name), aliasName, text);
			ULS.SendTraceTag(2115801u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
			throw new InvalidManagedPropertyValue(text);
		}
		if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(aliasName, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong | Microsoft.Office.Server.Search.StringRestrictions.MustAvoidRestrictedCharacters, Schema.MaxCharactersInCrawledPropName, out text) && !IsFormerOOTBAlias(aliasName))
		{
			text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Alias_Name), aliasName, text);
			ULS.SendTraceTag(1966675u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
			throw new InvalidManagedPropertyValue(text);
		}
		schema.Database.AddAlias(pid, aliasName, schema.GetSchemaIdForWrite());
	}

	/// <summary>Deletes the specified alias for the managed property.</summary>
	/// <param name="aliasName">A string that contains the alias to delete.</param>
	public void DeleteAlias(string aliasName)
	{
		SecurityCheckForWriters();
		ThrowIfNotBacked();
		EnsurePopulated();
		ThrowIfNoMap();
		if (!Schema.IsSchemaWithoutModifications)
		{
			schema.Database.DeleteAlias(pid, aliasName, schema.GetSchemaIdForWrite());
		}
	}

	/// <summary>Gets a string array that contains the aliases for a managed property.</summary>
	/// <returns>A string array that contains the managed property's aliases.</returns>
	public string[] GetAliases()
	{
		ThrowIfNotBacked();
		EnsurePopulated();
		return schema.Database.GetAliases(pid, schema.GetSchemaIdForRead());
	}

	/// <summary>Returns a Boolean value that indicates whether the managed property contains the specified alias.</summary>
	/// <returns>true if the managed property contains the alias; otherwise, false.</returns>
	/// <param name="aliasName">A string that contains the alias.</param>
	public bool ContainsAlias(string aliasName)
	{
		if (!Microsoft.Office.Server.Search.DataVerification.IsValidString(aliasName, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Schema.MaxCharactersInCrawledPropName, out var message))
		{
			message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_InvalidValue), Name, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Alias_Name), aliasName, message);
			ULS.SendTraceTag(1966676u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, message);
			throw new InvalidManagedPropertyValue(message);
		}
		return schema.Database.ContainsAlias(pid, aliasName, schema.GetSchemaIdForRead());
	}

	internal ManagedProperty(Schema schema, int schemaId, string name, ManagedDataType managedType)
	{
		this.schema = schema;
		this.name = name;
		description = "";
		this.managedType = managedType;
		this.schemaId = schemaId;
		searchable = true;
		retrievable = true;
		removeDuplicates = true;
		refinable = false;
		sortable = false;
		tokenNormalization = true;
		maxIndexedStringChars = 0;
		maxRetrievedChars = 65536;
		decimalPlaces = 4;
	}

	internal void MarkAsBacked()
	{
		isBacked = true;
	}

	internal void MarkAsChanged()
	{
		isChanged = true;
	}

	internal bool PotentiallyHasMultipleValues(MappingCollection mappings)
	{
		if (mappings == null || mappings.Count == 0 || respectPriority)
		{
			return false;
		}
		return mappings.Count > 1;
	}

	private void FixHasMultipleValues(bool hasMultipleValues)
	{
		SecurityCheckForTenant();
		schema.Database.SetHasMultipleValues(this, hasMultipleValues);
		this.hasMultipleValues = hasMultipleValues;
	}

	private void SecurityCheckForWriters()
	{
		schema.SecurityCheck(Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage);
	}

	private void SecurityCheckForTenant()
	{
		if (!schema.IsSchema(schemaId))
		{
			ULS.SendTraceTag(1340642u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Not allowed to update managed property {0}", name);
			throw new UnauthorizedAccessException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotAllowedToUpdateManagedProperty_FormatMessage), new object[1] { name }));
		}
	}

	private void ThrowIfNotBacked()
	{
		if (!isBacked)
		{
			ULS.SendTraceTag(1684878190u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Using deleted object {0}", name);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectDeletedException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedProperty_Name),
				name
			}));
		}
	}

	private void ThrowIfNoMap()
	{
		if (noMap)
		{
			throw new PropertyCannotHaveMappingsException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CannotHaveMappingsMessage));
		}
	}

	private void ThrowIfNoDelete()
	{
		if (noDelete)
		{
			throw new PropertyIsReadOnlyException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyChangesDisallowed));
		}
	}

	private void ThrowIfReadOnly()
	{
		if (isReadOnly)
		{
			throw new PropertyIsReadOnlyException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyChangesDisallowed));
		}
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
		isPopulated = true;
	}

	private bool IsFormerOOTBAlias(string aliasName)
	{
		if (IsSystemPid(PID) && AliasesOverridden)
		{
			return schema.Database.ContainsAlias(PID, aliasName, 0);
		}
		return false;
	}
}
