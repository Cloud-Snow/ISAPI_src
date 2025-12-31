using System;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal static class EntityInstanceEnumeratorFactory
{
	internal static IEntityInstanceEnumerator CreateEntityInstanceEnumerator(IEntity entity, IMethodInstance methodInstance, IFilterCollection filters, ILobSystemInstance lobSystemInstance, ExecutionCallBack executionCallBack)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		if (filters == null)
		{
			throw new ArgumentNullException("filters");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (executionCallBack == null)
		{
			throw new ArgumentNullException("executionCallBack");
		}
		bool? flag = null;
		INamedPropertyDictionary properties = methodInstance.GetProperties();
		if (properties.ContainsKey("BatchByDefault"))
		{
			bool? flag2 = properties["BatchByDefault"] as bool?;
			if (!flag2.HasValue)
			{
				throw new InvalidMetadataPropertyException("BatchByDefault", methodInstance.Name, typeof(IMethodInstance), ExceptionHelper.Instance);
			}
			flag = flag2.Value;
		}
		List<IFilter> list = new List<IFilter>();
		List<IFilter> list2 = new List<IFilter>();
		List<IFilter> list3 = new List<IFilter>();
		foreach (IFilter filter in filters)
		{
			switch (filter.FilterDescriptor.Type)
			{
			case FilterType.LastId:
				list.Add(filter);
				break;
			case FilterType.PageNumber:
				list2.Add(filter);
				break;
			case FilterType.Batching:
				list3.Add(filter);
				break;
			}
		}
		if (list.Count == 1 && list3.Count == 0 && list2.Count == 0)
		{
			if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, string.Concat("Using LastSeenId based batching for MethodInstance Name = '", methodInstance.Name, "' MethodInstanceType ='", methodInstance.MethodInstanceType, "'"));
			}
			return new LastSeenIdBasedBatchingEntityInstanceEnumerator(entity, methodInstance, filters, lobSystemInstance, executionCallBack, !flag.HasValue || flag.Value);
		}
		if (list.Count == 0 && list3.Count == 0 && list2.Count == 1)
		{
			if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, string.Concat("Using Page Number based batching for MethodInstance Name = '", methodInstance.Name, "' MethodInstanceType ='", methodInstance.MethodInstanceType, "'"));
			}
			return new PagingEntityInstanceEnumerator(entity, methodInstance, filters, lobSystemInstance, executionCallBack, flag.HasValue && flag.Value);
		}
		if (list.Count == 0 && list3.Count > 0 && list2.Count == 0)
		{
			if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, string.Concat("Using Custom batching based on Batching Filters for MethodInstance Name = '", methodInstance.Name, "' MethodInstanceType ='", methodInstance.MethodInstanceType, "'"));
			}
			return new CustomBatchedEntityInstanceEnumerator(entity, methodInstance, filters, lobSystemInstance, executionCallBack, !flag.HasValue || flag.Value);
		}
		if (list.Count > 0 || list3.Count > 0 || list2.Count > 0)
		{
			if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, string.Concat("Resorting to non batched behavior for MethodInstance Name = '", methodInstance.Name, "' MethodInstanceType ='", methodInstance.MethodInstanceType, "' as the batching pattern could not be deciphered from filters"));
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Number of LastIdFilters:" + list.Count);
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Number of PageNumberFilters:" + list2.Count);
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Number of BatchingFilters:" + list3.Count);
			}
		}
		else if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
		{
			PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, string.Concat("Resorting to non batched behavior for MethodInstance Name = '", methodInstance.Name, "' MethodInstanceType ='", methodInstance.MethodInstanceType, "' as no batching pattern could be found"));
		}
		return executionCallBack(entity, methodInstance, filters, lobSystemInstance);
	}
}
