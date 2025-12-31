using System;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class LastSeenIdBasedBatchingEntityInstanceEnumerator : CustomBatchedEntityInstanceEnumerator
{
	private Identity lastSeenIdentity;

	internal LastSeenIdBasedBatchingEntityInstanceEnumerator(IEntity entity, IMethodInstance methodInstance, IFilterCollection filters, ILobSystemInstance lobSystemInstance, ExecutionCallBack executioncallBack, bool isBatchingEnabled)
		: base(entity, methodInstance, filters, lobSystemInstance, executioncallBack, isBatchingEnabled)
	{
	}

	protected override void InitializeFilterForNextBatch(IFilter filter)
	{
		if (filter == null)
		{
			throw new ArgumentNullException("filter");
		}
		if (filter.FilterDescriptor.Type == FilterType.LastId && lastSeenIdentity != null)
		{
			List<object> value = new List<object>(lastSeenIdentity.GetIdentifierValues());
			((LastIdFilter)filter)[0] = value;
		}
		else
		{
			base.InitializeFilterForNextBatch(filter);
		}
	}

	protected override void ProcessEntityInstanceEnumerated(IEntityInstance iei)
	{
		base.ProcessEntityInstanceEnumerated(iei);
		if (iei == null)
		{
			throw new ArgumentNullException("iei");
		}
		lastSeenIdentity = iei.GetIdentity();
	}
}
