using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.Claims;

public class SPClaimsMigrationConfiguration
{
	private Dictionary<Guid, Guid> m_FarmIdMappings;

	private HashSet<string> m_SourceSkipMigrationList;

	private Dictionary<string, SPMigrationMappingData> m_MappingData;

	public Dictionary<Guid, Guid> FarmIdMappings => m_FarmIdMappings;

	public HashSet<string> SourceSkipMigrationList => m_SourceSkipMigrationList;

	public Dictionary<string, SPMigrationMappingData> MappingData => m_MappingData;

	public SPClaimsMigrationConfiguration()
	{
		m_FarmIdMappings = new Dictionary<Guid, Guid>();
		m_SourceSkipMigrationList = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		m_MappingData = new Dictionary<string, SPMigrationMappingData>(StringComparer.OrdinalIgnoreCase);
	}

	public SPClaimsMigrationConfiguration(Dictionary<Guid, Guid> farmIdMappings, HashSet<string> sourceEntitiesToSkip, Dictionary<string, SPMigrationMappingData> entityMappingData)
	{
		if (farmIdMappings == null)
		{
			m_FarmIdMappings = new Dictionary<Guid, Guid>();
		}
		else
		{
			m_FarmIdMappings = farmIdMappings;
		}
		if (sourceEntitiesToSkip == null)
		{
			m_SourceSkipMigrationList = new HashSet<string>();
		}
		else if (StringComparer.OrdinalIgnoreCase == sourceEntitiesToSkip.Comparer)
		{
			m_SourceSkipMigrationList = sourceEntitiesToSkip;
		}
		else
		{
			m_SourceSkipMigrationList = new HashSet<string>(sourceEntitiesToSkip, StringComparer.OrdinalIgnoreCase);
		}
		if (entityMappingData == null)
		{
			m_MappingData = new Dictionary<string, SPMigrationMappingData>(StringComparer.OrdinalIgnoreCase);
		}
		else
		{
			m_MappingData = new Dictionary<string, SPMigrationMappingData>(entityMappingData, StringComparer.OrdinalIgnoreCase);
		}
	}

	public static Dictionary<string, SPMigrationMappingData> LoadMapList(string filePath)
	{
		if (string.IsNullOrEmpty(filePath))
		{
			ULS.SendTraceTag(6943808u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The filePath was null or empty. FilePath: '{0}'.", filePath);
			throw new ArgumentNullException("filePath");
		}
		FileInfo fileInfo = new FileInfo(filePath);
		if (!fileInfo.Exists)
		{
			ULS.SendTraceTag(6943809u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The filePath points to a non-existing file. FilePath: '{0}'.", filePath);
			throw new FileNotFoundException();
		}
		Dictionary<string, SPMigrationMappingData> dictionary = new Dictionary<string, SPMigrationMappingData>(StringComparer.OrdinalIgnoreCase);
		try
		{
			using FileStream stream = fileInfo.Open(FileMode.Open, FileAccess.Read, FileShare.None);
			using StreamReader streamReader = new StreamReader(stream);
			string text = null;
			string[] array = null;
			string text2 = null;
			string text3 = null;
			string text4 = null;
			while (true)
			{
				text = streamReader.ReadLine();
				array = null;
				text2 = null;
				text3 = null;
				text4 = null;
				if (text == null)
				{
					break;
				}
				if (string.IsNullOrEmpty(text))
				{
					continue;
				}
				if ((array = text.Split(new char[1] { ',' }, 3)) == null || 3 != array.Length || string.IsNullOrEmpty(array[0]) || string.IsNullOrEmpty(array[1]) || string.IsNullOrEmpty(array[2]))
				{
					ULS.SendTraceTag(5793808u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Could not parse line. Line: '{0}'.", text);
					continue;
				}
				text2 = array[0].Trim();
				text3 = array[1].Trim();
				text4 = array[2].Trim();
				if (dictionary.ContainsKey(text2))
				{
					ULS.SendTraceTag(5793809u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Verbose, "Line using duplicate key. Line: '{0}'.", text);
				}
				else
				{
					SPMigrationMappingData value = new SPMigrationMappingData(text3, text4);
					dictionary.Add(text2, value);
				}
			}
			return dictionary;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5793810u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Exception during loading the map file. File: '{0}', Exception '{1}'.", filePath, ex);
			throw;
		}
	}

	public static HashSet<string> LoadSkipList(string filePath)
	{
		if (string.IsNullOrEmpty(filePath))
		{
			ULS.SendTraceTag(6943810u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The filePath is null or empty.");
			throw new ArgumentNullException("filePath");
		}
		FileInfo fileInfo = new FileInfo(filePath);
		if (!fileInfo.Exists)
		{
			ULS.SendTraceTag(6943811u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The filePath does not exist.");
			throw new FileNotFoundException();
		}
		HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		try
		{
			using FileStream stream = fileInfo.Open(FileMode.Open, FileAccess.Read, FileShare.None);
			using StreamReader streamReader = new StreamReader(stream);
			while (true)
			{
				string text = streamReader.ReadLine();
				if (text != null)
				{
					if (!string.IsNullOrEmpty(text))
					{
						hashSet.Add(text);
					}
					continue;
				}
				break;
			}
			return hashSet;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5793811u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Exception during loading the skip file. File: '{0}', Exception '{1}'.", filePath, ex);
			throw;
		}
	}

	public virtual SPMigrationMappingData GetMappingDataForEntity(SPMigrationEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6943812u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrationMappingData result = null;
		if (MappingData.ContainsKey(entity.Name))
		{
			result = MappingData[entity.Name];
		}
		else if (entity.NameClaim != null && MappingData.ContainsKey(entity.NameClaim.Value))
		{
			result = MappingData[entity.NameClaim.Value];
		}
		else if (!entity.IncludesKey)
		{
			ULS.SendTraceTag(5325905u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "Entity does not have key and we found no match in mapping file for the name . '{0}'.", entity.LogString());
			result = null;
		}
		else if (MappingData.ContainsKey(entity.Key))
		{
			result = MappingData[entity.Key];
		}
		else if (entity.KeyClaim != null && MappingData.ContainsKey(entity.KeyClaim.Value))
		{
			result = MappingData[entity.KeyClaim.Value];
		}
		return result;
	}

	public virtual bool IsEntityOnSourceSkipMigrationList(SPMigrationEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6943813u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		bool result = false;
		if (SourceSkipMigrationList.Contains(entity.Name))
		{
			result = true;
		}
		else if (entity.NameClaim != null && SourceSkipMigrationList.Contains(entity.NameClaim.Value))
		{
			result = true;
		}
		else if (!entity.IncludesKey)
		{
			ULS.SendTraceTag(5325906u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "Entity does not have key and we didn't find the name on the skip list. '{0}'.", entity.LogString());
			result = false;
		}
		else if (SourceSkipMigrationList.Contains(entity.Key))
		{
			result = true;
		}
		else if (entity.KeyClaim != null && SourceSkipMigrationList.Contains(entity.KeyClaim.Value))
		{
			result = true;
		}
		return result;
	}
}
