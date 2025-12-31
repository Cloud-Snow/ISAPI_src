using System.Collections.Generic;
using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.SearchCore.TenantMapping.Location;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.TenantMapping.CTS;

namespace Microsoft.Office.Server.Search.TenantMapping;

public sealed class TenantIndexSystemMappingBinder : AbstractEvaluatorBinder
{
	internal delegate List<Microsoft.Office.Server.Search.Administration.SearchSetting> SearchSettingFetcher();

	private readonly ITenantLocationLookup tenantLocationLookup;

	internal TenantIndexSystemMappingBinder(ITenantLocationLookup tenantLocationLookup)
	{
		this.tenantLocationLookup = tenantLocationLookup;
	}

	public override Evaluator BindEvaluator(OperatorBase op, IEvaluationContext context)
	{
		if (op is TenantIndexSystemMappingFeedOperator)
		{
			return new Microsoft.Office.Server.Search.TenantMapping.CTS.TenantIndexSystemMappingFeedEvaluator(tenantLocationLookup);
		}
		return null;
	}

	protected override void AddBoundOperators()
	{
		Add(typeof(TenantIndexSystemMappingFeedOperator));
	}
}
