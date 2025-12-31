using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.Utils.Topology;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class IndexSystemRepository : IIndexSystemRepository
{
	private readonly Microsoft.Office.Server.Search.Administration.Topology.SearchIndexSystemDao indexSystemDao;

	private readonly ITopologyConfiguration config;

	private readonly List<SearchIndexSystemInfo> indexSystems = new List<SearchIndexSystemInfo>();

	private readonly IIndexSystemGenerator indexSystemGenerator;

	internal IndexSystemRepository(Microsoft.Office.Server.Search.Administration.IDbSession session, ITopologyConfiguration config)
	{
		indexSystemDao = new Microsoft.Office.Server.Search.Administration.Topology.SearchIndexSystemDao(session);
		this.config = config;
	}

	internal IndexSystemRepository(Microsoft.Office.Server.Search.Administration.IDbSession session, ITopologyConfiguration config, IIndexSystemGenerator indexSystemGenerator)
	{
		indexSystemDao = new Microsoft.Office.Server.Search.Administration.Topology.SearchIndexSystemDao(session);
		this.config = config;
		this.indexSystemGenerator = indexSystemGenerator;
	}

	private IEnumerable<SearchIndexSystemInfo> GenerateDefaults()
	{
		if (indexSystemGenerator == null)
		{
			return indexSystems.ToList();
		}
		return indexSystemGenerator.Generate();
	}

	private IEnumerable<SearchIndexSystemInfo> ReadAllFromDb()
	{
		IEnumerable<SearchIndexSystemInfo> enumerable = indexSystemDao.LoadAll();
		if (!enumerable.Any())
		{
			return GenerateDefaults();
		}
		return enumerable;
	}

	public IEnumerable<SearchIndexSystemInfo> GetAll()
	{
		if (indexSystemDao.TableExists())
		{
			return ReadAllFromDb();
		}
		if (!indexSystems.Any())
		{
			return GenerateDefaults();
		}
		return indexSystems.ToList();
	}

	public IEnumerable<SearchIndexSystemInfo> GetAll(IndexSystemIndexType type)
	{
		return from x in GetAll()
			where x.Type == type
			select x;
	}

	public SearchIndexSystemInfo Get(string indexSystemName)
	{
		return GetAll().FirstOrDefault((SearchIndexSystemInfo info) => info.IndexSystemName.Equals(indexSystemName));
	}

	public SearchIndexSystemInfo Get(int indexSystemOrdinal, IndexSystemIndexType type)
	{
		return GetAll().FirstOrDefault((SearchIndexSystemInfo info) => info.Ordinal.Equals(indexSystemOrdinal) && info.Type == type);
	}

	public virtual void Update(SearchIndexSystemInfo newIndexSystemInfo, SearchIndexSystemInfo oldIndexSystemInfo)
	{
		foreach (SearchIndexSystemInfo item in GetAll())
		{
			if (item.Ordinal == oldIndexSystemInfo.Ordinal && item.Type == oldIndexSystemInfo.Type)
			{
				if (!item.Equals(oldIndexSystemInfo))
				{
					throw new OutdatedUpdateException(string.Concat("Existing index system information doesn't match the updated reference: Expected ", item, ", got ", oldIndexSystemInfo));
				}
				break;
			}
		}
		if (indexSystemDao.TableExists())
		{
			indexSystemDao.Update(newIndexSystemInfo, oldIndexSystemInfo);
			return;
		}
		indexSystems.RemoveAll((SearchIndexSystemInfo x) => x.Ordinal == newIndexSystemInfo.Ordinal && x.Type == newIndexSystemInfo.Type);
		indexSystems.Add(newIndexSystemInfo);
	}

	private void VerifyAddition(SearchIndexSystemInfo newIndexSystem)
	{
		foreach (SearchIndexSystemInfo item in GetAll())
		{
			if (item.IndexSystemName.Equals(newIndexSystem.IndexSystemName))
			{
				throw new InvalidOperationException("Another index system is registered with name " + newIndexSystem.IndexSystemName + ": " + item);
			}
			if (item.Ordinal == newIndexSystem.Ordinal && item.Type == newIndexSystem.Type)
			{
				throw new InvalidOperationException(string.Concat("Another index system is registered with ordinal ", newIndexSystem.Ordinal, " for type ", newIndexSystem.Type, " : ", item));
			}
		}
	}

	public virtual void Add(SearchIndexSystemInfo indexSystemInfo)
	{
		VerifyAddition(indexSystemInfo);
		if (indexSystemDao.TableExists())
		{
			indexSystemDao.Store(indexSystemInfo);
		}
		else
		{
			indexSystems.Add(indexSystemInfo);
		}
	}

	public void Remove(string indexSystemName)
	{
		foreach (SearchIndexSystemInfo item in GetAll())
		{
			if (item.IndexSystemName.Equals(indexSystemName))
			{
				if (indexSystemDao.TableExists())
				{
					indexSystemDao.Delete(item);
				}
				else
				{
					indexSystems.Remove(item);
				}
				break;
			}
		}
	}
}
