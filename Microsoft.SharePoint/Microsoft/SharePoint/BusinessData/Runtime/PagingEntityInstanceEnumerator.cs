using System;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class PagingEntityInstanceEnumerator : CustomBatchedEntityInstanceEnumerator
{
	internal PagingEntityInstanceEnumerator(IEntity entity, IMethodInstance methodInstance, IFilterCollection filters, ILobSystemInstance lobSystemInstance, ExecutionCallBack executioncallBack, bool isBatchingEnabled)
		: base(entity, methodInstance, filters, lobSystemInstance, executioncallBack, isBatchingEnabled)
	{
	}

	protected override void InitializeFilterForNextBatch(IFilter filter)
	{
		if (filter == null)
		{
			throw new ArgumentNullException("filter");
		}
		if (filter.FilterDescriptor.Type == FilterType.PageNumber)
		{
			((PageNumberFilter)filter).Value++;
		}
		else
		{
			base.InitializeFilterForNextBatch(filter);
		}
	}
}
