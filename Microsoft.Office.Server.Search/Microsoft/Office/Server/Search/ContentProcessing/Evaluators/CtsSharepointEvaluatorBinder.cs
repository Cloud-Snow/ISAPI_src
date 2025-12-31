using System.Collections.Generic;
using Microsoft.Ceres.ContentEngine.Operators.Security;
using Microsoft.Ceres.ContentEngine.Processing.Security;
using Microsoft.Ceres.CoreServices.Services.Container;
using Microsoft.Ceres.CoreServices.Services.DependencyInjection;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Office.Server.Search.ContentProcessing.Operators;
using Microsoft.Office.Server.Search.TenantMapping.CTS;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators;

[DynamicComponent]
public class CtsSharepointEvaluatorBinder : AbstractContainerManaged
{
	private class CtsSharepointEvaluatorBinderImpl : AbstractEvaluatorBinder
	{
		private INodeLocal nodeLocal;

		public CtsSharepointEvaluatorBinderImpl(INodeLocal nodeLocal)
		{
			this.nodeLocal = nodeLocal;
		}

		public override Evaluator BindEvaluator(OperatorBase op, IEvaluationContext context)
		{
			if (op is PropertyReporterOperator)
			{
				return new Microsoft.Office.Server.Search.ContentProcessing.Evaluators.PropertyReporterEvaluator();
			}
			if (op is ContentEnrichmentClientOperator)
			{
				return new ContentEnrichmentClientEvaluator();
			}
			if (op is TenantIndexSystemMappingFeedOperator)
			{
				return new Microsoft.Office.Server.Search.TenantMapping.CTS.TenantIndexSystemMappingFeedEvaluator();
			}
			if (op is HybridClaimsConverterOperator)
			{
				return new HybridClaimsConverterEvaluator(nodeLocal);
			}
			if (op is HybridMsPermissionOperator)
			{
				return new HybridMsPermissionEvaluator(nodeLocal);
			}
			return null;
		}

		protected override void AddBoundOperators()
		{
			Add(typeof(PropertyReporterOperator));
			Add(typeof(ContentEnrichmentClientOperator));
			Add(typeof(TenantIndexSystemMappingFeedOperator));
			Add(typeof(HybridClaimsConverterOperator));
			Add(typeof(HybridMsPermissionOperator));
		}
	}

	internal static INodeLocal LocalNode { get; private set; }

	[Injected]
	public INodeLocal NodeLocal
	{
		get
		{
			return LocalNode;
		}
		set
		{
			LocalNode = value;
		}
	}

	[Exposed]
	public IEvaluatorBinder SharePointEvaluatorBinder
	{
		get
		{
			RegisterClaimsData();
			return new CtsSharepointEvaluatorBinderImpl(NodeLocal);
		}
	}

	private void RegisterClaimsData()
	{
		if (AbstractClaimsConverterProducer<ClaimsConverterOperator>.RegisteredClaimTypes != null)
		{
			return;
		}
		SPClaimProviderManager local = SPClaimProviderManager.Local;
		if (!(local != null))
		{
			return;
		}
		Dictionary<char, string> dictionary = new Dictionary<char, string>();
		foreach (KeyValuePair<char, string> claimTypeEncoding in local.GetClaimTypeEncodings())
		{
			dictionary.Add(claimTypeEncoding.Key, claimTypeEncoding.Value);
		}
		AbstractClaimsConverterProducer<ClaimsConverterOperator>.RegisteredClaimTypes = dictionary;
	}
}
