using System;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class CustomBatchedEntityInstanceEnumerator : BatchableEntityInstanceEnumerator
{
	internal CustomBatchedEntityInstanceEnumerator(IEntity entity, IMethodInstance methodInstance, IFilterCollection filters, ILobSystemInstance lobSystemInstance, ExecutionCallBack executioncallBack, bool isBatchingEnabled)
		: base(entity, methodInstance, filters, lobSystemInstance, executioncallBack, isBatchingEnabled)
	{
	}

	protected override void InitializeFilterForNextBatch(IFilter filter)
	{
		if (filter == null)
		{
			throw new ArgumentNullException("filter");
		}
		if (filter.FilterDescriptor.Type == FilterType.InputOutput || filter.FilterDescriptor.Type == FilterType.Batching)
		{
			InputOutputFilter inputOutputFilter = (InputOutputFilter)filter;
			inputOutputFilter[0] = inputOutputFilter.Value;
		}
	}

	protected override bool HasMoreBatches(IFilterCollection filters)
	{
		if (filters == null)
		{
			throw new ArgumentNullException("filters");
		}
		bool flag = false;
		bool flag2 = false;
		foreach (IFilter filter in filters)
		{
			if (filter.FilterDescriptor.Type == FilterType.BatchingTermination)
			{
				flag = flag || ((BatchingTerminationFilter)filter).IsTerminated;
				flag2 = true;
			}
		}
		if (flag2)
		{
			return !flag;
		}
		return base.HasMoreBatches(filters);
	}
}
