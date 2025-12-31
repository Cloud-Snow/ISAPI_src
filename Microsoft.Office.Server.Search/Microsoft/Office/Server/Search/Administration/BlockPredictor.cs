using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.Administration;

internal class BlockPredictor
{
	private ReaderWriterLockSlim mLock = new ReaderWriterLockSlim();

	private Dictionary<Guid, Microsoft.Office.Server.Search.Administration.BlockClickPredictModel> ModelsByTenant;

	internal Microsoft.Office.Server.Search.Administration.BlockClickPredictModel Prior { get; set; }

	internal BlockPredictor()
	{
		ModelsByTenant = new Dictionary<Guid, Microsoft.Office.Server.Search.Administration.BlockClickPredictModel>();
		Prior = new Microsoft.Office.Server.Search.Administration.BlockClickPredictModel();
		Prior.CreateFromOOBPrior();
	}

	internal bool InMemoryModelIsStale(Guid tenantId, DateTime latestModelTimeStampFromSql)
	{
		if (ModelsByTenant.ContainsKey(tenantId))
		{
			return latestModelTimeStampFromSql > ModelsByTenant[tenantId].LastObservationTime;
		}
		return true;
	}

	internal void Add(Guid tenantId, Microsoft.Office.Server.Search.Administration.BlockClickPredictModel m)
	{
		mLock.EnterWriteLock();
		try
		{
			ModelsByTenant.Add(tenantId, m);
		}
		finally
		{
			mLock.ExitWriteLock();
		}
	}

	internal DateTime GetLastObservationTime()
	{
		DateTime dateTime = DateTime.UtcNow - TimeSpan.FromDays(Microsoft.Office.Server.Search.Administration.BlockClickPredictModel.OldestModelInDays);
		foreach (Microsoft.Office.Server.Search.Administration.BlockClickPredictModel value in ModelsByTenant.Values)
		{
			if (value.LastObservationTime > dateTime)
			{
				dateTime = value.LastObservationTime;
			}
		}
		return dateTime;
	}

	internal void SetLastObservationTime(DateTime dt)
	{
		foreach (Microsoft.Office.Server.Search.Administration.BlockClickPredictModel value in ModelsByTenant.Values)
		{
			value.LastObservationTime = dt;
		}
	}

	internal void AddQueryHashToHead(Guid tenantId, int qHash)
	{
		if (!ModelsByTenant.ContainsKey(tenantId))
		{
			Microsoft.Office.Server.Search.Administration.BlockClickPredictModel blockClickPredictModel = new Microsoft.Office.Server.Search.Administration.BlockClickPredictModel();
			blockClickPredictModel.CreateFromOOBPrior();
			ModelsByTenant.Add(tenantId, blockClickPredictModel);
		}
		ModelsByTenant[tenantId].AddQueryHashToHead(qHash);
	}

	internal double Predict(Guid tenantId, QueryLogPageImpressionBlock x)
	{
		double result = Microsoft.Office.Server.Search.Administration.BlockClickPredictModel.ErrorPClick;
		if (ModelsByTenant.ContainsKey(tenantId))
		{
			result = ModelsByTenant[tenantId].Predict(x);
		}
		else if (Prior != null)
		{
			result = Prior.Predict(x);
		}
		return result;
	}

	internal void Update(QueryLogPageImpressionBlock x)
	{
		if (!ModelsByTenant.ContainsKey(x.TenantId))
		{
			Microsoft.Office.Server.Search.Administration.BlockClickPredictModel blockClickPredictModel = new Microsoft.Office.Server.Search.Administration.BlockClickPredictModel();
			blockClickPredictModel.CreateFromOOBPrior();
			ModelsByTenant.Add(x.TenantId, blockClickPredictModel);
		}
		ModelsByTenant[x.TenantId].Update(x);
	}

	internal void PruneQueryIds()
	{
		foreach (Microsoft.Office.Server.Search.Administration.BlockClickPredictModel value in ModelsByTenant.Values)
		{
			value.PruneQueryIds();
		}
	}

	internal void WriteModels(SearchServiceApplication searchApp)
	{
		foreach (KeyValuePair<Guid, Microsoft.Office.Server.Search.Administration.BlockClickPredictModel> item in ModelsByTenant)
		{
			Guid key = item.Key;
			Microsoft.Office.Server.Search.Administration.BlockClickPredictModel value = item.Value;
			value.WriteModel(searchApp, key);
		}
	}
}
