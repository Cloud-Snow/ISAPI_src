using System;
using System.Collections.Generic;
using Microsoft.Ceres.SearchCore.Admin.Config;

namespace Microsoft.Office.Server.Search.Administration;

internal interface IRankingDatabase
{
	List<RankingModel> GetRankingModels(Ranking manager, RankingFilter rankingFilter);

	IEnumerable<IRankingModel> GetAllRankingModelsForCeres();

	void AddRankingModel(Ranking manager, RankingModel model, int maxRankingModelsPerTenant);

	void RemoveRankingModel(Ranking manager, RankingModel model);

	void RemoveRelevanceSettingsForTenant(Guid tenantId);
}
