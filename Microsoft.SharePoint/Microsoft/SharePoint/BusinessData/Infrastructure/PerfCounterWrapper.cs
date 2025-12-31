using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

internal static class PerfCounterWrapper
{
	private static object lockObject = new object();

	private static Dictionary<POIDBase, Dictionary<string, int>> instances = new Dictionary<POIDBase, Dictionary<string, int>>(5);

	private static int GetCounterInstanceHandle(POIDBase poid, string instanceName)
	{
		lock (lockObject)
		{
			if (!instances.ContainsKey(poid))
			{
				int num = ULS.PerfmonInstanceCreate(poid, instanceName);
				if (num >= 0)
				{
					Dictionary<string, int> dictionary = new Dictionary<string, int>(5);
					dictionary.Add(instanceName, num);
					instances.Add(poid, dictionary);
				}
				return num;
			}
			if (!instances[poid].ContainsKey(instanceName))
			{
				int num2 = ULS.PerfmonInstanceCreate(poid, instanceName);
				if (num2 >= 0)
				{
					instances[poid].Add(instanceName, num2);
				}
				return num2;
			}
			return instances[poid][instanceName];
		}
	}

	internal static void IncrementCounterInstance(POIDBase poid, PCIDBase pcid, string instanceName)
	{
		IncrementCounterInstance(poid, pcid, instanceName, 1L);
	}

	internal static void IncrementCounterInstance(POIDBase poid, PCIDBase pcid, string instanceName, long value)
	{
		if (!string.IsNullOrEmpty(instanceName))
		{
			int counterInstanceHandle = GetCounterInstanceHandle(poid, instanceName);
			if (value == 1)
			{
				ULS.PerfmonInstanceEvent(counterInstanceHandle, pcid);
			}
			else
			{
				ULS.PerfmonInstanceIncrement(counterInstanceHandle, pcid, value);
			}
		}
	}

	internal static void SetCounterInstance(POIDBase poid, PCIDBase pcid, string instanceName, long value)
	{
		if (!string.IsNullOrEmpty(instanceName))
		{
			int counterInstanceHandle = GetCounterInstanceHandle(poid, instanceName);
			ULS.PerfmonInstanceSet(counterInstanceHandle, pcid, value);
		}
	}

	internal static void IncrementCounter(PCIDBase pcid)
	{
		ULS.PerfmonEvent(pcid);
	}

	internal static void IncrementCounter(PCIDBase pcid, long value)
	{
		ULS.PerfmonIncrement(pcid, value);
	}

	internal static void SetCounter(PCIDBase pcid, long value)
	{
		ULS.PerfmonSet(pcid, value);
	}

	private static PCIDBase GetOnlinePcidFromMethodInstanceType(MethodInstanceType methodInstanceType)
	{
		return methodInstanceType switch
		{
			MethodInstanceType.Finder => PCID.FindersPerSecond, 
			MethodInstanceType.SpecificFinder => PCID.SpecificFindersPerSecond, 
			MethodInstanceType.GenericInvoker => PCID.GenericInvokersPerSecond, 
			MethodInstanceType.IdEnumerator => PCID.IdEnumeratorsPerSecond, 
			MethodInstanceType.Scalar => PCID.ScalarsPerSecond, 
			MethodInstanceType.AccessChecker => PCID.AccessCheckersPerSecond, 
			MethodInstanceType.Creator => PCID.CreatorsPerSecond, 
			MethodInstanceType.Updater => PCID.UpdatersPerSecond, 
			MethodInstanceType.Deleter => PCID.DeletersPerSecond, 
			MethodInstanceType.ChangedIdEnumerator => PCID.ChangedIdEnumeratorsPerSecond, 
			MethodInstanceType.DeletedIdEnumerator => PCID.DeletedIdEnumeratorsPerSecond, 
			MethodInstanceType.AssociationNavigator => PCID.AssociationNavigatorsPerSecond, 
			MethodInstanceType.Associator => PCID.AssociatorsPerSecond, 
			MethodInstanceType.Disassociator => PCID.DisassociatorsPerSecond, 
			MethodInstanceType.StreamAccessor => PCID.StreamAccessorsPerSecond, 
			MethodInstanceType.BinarySecurityDescriptorAccessor => PCID.BinarySecurityDescriptorAccessorsPerSecond, 
			MethodInstanceType.BulkSpecificFinder => PCID.BulkSpecificFindersPerSecond, 
			MethodInstanceType.BulkAssociatedIdEnumerator => PCID.BulkAssociatedIdEnumeratorsPerSecond, 
			MethodInstanceType.BulkAssociationNavigator => PCID.BulkAssociationNavigatorsPerSecond, 
			MethodInstanceType.BulkIdEnumerator => PCID.BulkIdEnumeratorsPerSecond, 
			_ => null, 
		};
	}

	internal static void IncrementBdcOnlineStereotypeCounterInstance(MethodInstanceType methodInstanceType, string instanceName)
	{
		if (!string.IsNullOrEmpty(instanceName))
		{
			PCIDBase onlinePcidFromMethodInstanceType = GetOnlinePcidFromMethodInstanceType(methodInstanceType);
			if (onlinePcidFromMethodInstanceType != null)
			{
				IncrementCounterInstance(POID.BdcOnline_Obj, onlinePcidFromMethodInstanceType, instanceName, 1L);
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.TotalCallsPerSecond, instanceName, 1L);
			}
		}
	}

	internal static void IncrementBdcOnlineCounterInstance(BdcOnlinePerfCounter counter, string instanceName)
	{
		if (!string.IsNullOrEmpty(instanceName))
		{
			switch (counter)
			{
			case BdcOnlinePerfCounter.FindersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.FindersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.SpecificFindersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.SpecificFindersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.GenericInvokersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.GenericInvokersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.IdEnumeratorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.IdEnumeratorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.ScalarsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.ScalarsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.AccessCheckersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.AccessCheckersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.CreatorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.CreatorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.UpdatersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.UpdatersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.DeletersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.DeletersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.ChangedIdEnumeratorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.ChangedIdEnumeratorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.DeletedIdEnumeratorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.DeletedIdEnumeratorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.AssociationNavigatorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.AssociationNavigatorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.AssociatorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.AssociatorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.DisassociatorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.DisassociatorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.StreamAccessorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.StreamAccessorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.BinarySecurityDesciptorAcessorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.BinarySecurityDescriptorAccessorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.BulkSpecificFindersPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.BulkSpecificFindersPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.BulkAssociatedIdEnumeratorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.BulkAssociatedIdEnumeratorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.BulkAssociationNavigatorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.BulkAssociationNavigatorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.BulkIdEnumeratorsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.BulkIdEnumeratorsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.TotalCallsPerSecond:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.TotalCallsPerSecond, instanceName);
				break;
			case BdcOnlinePerfCounter.TotalFailures:
				IncrementCounterInstance(POID.BdcOnline_Obj, PCID.OnlineFailures, instanceName);
				break;
			}
		}
	}

	internal static void IncrementBdcMetadataCounter(BdcMetadataPerfCounter counter)
	{
		IncrementBdcMetadataCounter(counter, 1L);
	}

	internal static void IncrementBdcMetadataCounter(BdcMetadataPerfCounter counter, long value)
	{
		switch (counter)
		{
		case BdcMetadataPerfCounter.CacheHitsPerSecond:
			IncrementCounter(PCID.CacheHitsPerSecond, value);
			break;
		case BdcMetadataPerfCounter.CacheMissesPerSecond:
			IncrementCounter(PCID.CacheMissesPerSecond, value);
			break;
		}
	}
}
