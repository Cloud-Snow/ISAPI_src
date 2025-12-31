using System;
using System.Collections.Generic;
using System.Web.UI;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Discovery.WebControls;

internal class SPListComplianceAdapter : Control, IFormDelegateControlSource
{
	void IFormDelegateControlSource.OnFormInit(object objOfInterest)
	{
		if (objOfInterest is KeyValuePair<object, object> keyValuePair)
		{
			SPListItem sPListItem = keyValuePair.Key as SPListItem;
			object[] array = keyValuePair.Value as object[];
			if (sPListItem == null)
			{
				ULS.SendTraceTag(6944835u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPListComplianceAdapter - OnFormInit called without providing a SPListItem object.");
				throw new ArgumentException("listItem");
			}
			if (array == null || array.Length == 0)
			{
				ULS.SendTraceTag(6944836u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPListComplianceAdapter - OnFormInit called without providing any arguments.");
				throw new ArgumentException("No arguments passed to SPListItemComplicanceAdapter");
			}
			if (!(array[0] is SPPolicyTipListItemOperation))
			{
				ULS.SendTraceTag(6944837u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPListComplianceAdapter - OnFormInit called without providing a SPPolicyTipListItemOperation as the first parameter.");
			}
			switch ((SPPolicyTipListItemOperation)array[0])
			{
			case SPPolicyTipListItemOperation.GetDLPPolicyTip:
			{
				SPPolicyStoreProxy sPPolicyStoreProxy = new SPPolicyStoreProxy(sPListItem.Web);
				sPListItem.DlpPolicyTip = sPPolicyStoreProxy.GetComplianceItemPolicyTip(sPListItem);
				break;
			}
			case SPPolicyTipListItemOperation.OverridePolicyTip:
				OverridePolicyTip(sPListItem, array);
				break;
			default:
				ULS.SendTraceTag(6944838u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPListComplianceAdapter - OnFormInit called with invalid SPCompolianceListItemOperation value.");
				throw new ArgumentException("Invalid arguments passed to SPListItemComplicanceAdapter:" + array[0]);
			}
			return;
		}
		ULS.SendTraceTag(6944839u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPListComplianceAdapter - OnFormInit called with invalid object type.");
		throw new ArgumentException("Invalid object type passed to SPListItemComplicanceAdapter");
	}

	void IFormDelegateControlSource.OnFormSave(object objOfInterest)
	{
		throw new NotImplementedException();
	}

	private void OverridePolicyTip(SPListItem listItem, object[] args)
	{
		if (args.Length != 3)
		{
			ULS.SendTraceTag(6944840u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPListComplianceAdapter - OverridePolicyTip was called without passing the correct number of arguments.");
			throw new ArgumentException("Invalid number of arguments passed to SPListItemComplicanceAdapter.OverridePolicyTip:" + args.Length);
		}
		SPPolicyTipUserAction spUserAction = (SPPolicyTipUserAction)args[1];
		string justification = args[2] as string;
		SPPolicyStoreProxy sPPolicyStoreProxy = new SPPolicyStoreProxy(listItem.Web);
		DlpOverrideHelper.DlpOverrideResult overrideResult = sPPolicyStoreProxy.SetComplianceItemUserAction(listItem, ConvertToUpeUserAction(spUserAction), justification);
		listItem.OverridePolicyTipResult = ConvertToSPDlpOverrideResult(overrideResult);
	}

	private static ComplianceItemUserAction ConvertToUpeUserAction(SPPolicyTipUserAction spUserAction)
	{
		return spUserAction switch
		{
			SPPolicyTipUserAction.ReportFalsePositive => ComplianceItemUserAction.ReportFalsePositive, 
			SPPolicyTipUserAction.Override => ComplianceItemUserAction.Override, 
			_ => throw new NotSupportedException(string.Concat(spUserAction, " is not supported for user action!")), 
		};
	}

	private static SPPolicyTipUserActionResult ConvertToSPDlpOverrideResult(DlpOverrideHelper.DlpOverrideResult overrideResult)
	{
		return overrideResult switch
		{
			DlpOverrideHelper.DlpOverrideResult.None => SPPolicyTipUserActionResult.None, 
			DlpOverrideHelper.DlpOverrideResult.FalsePositiveReported => SPPolicyTipUserActionResult.FalsePositiveReported, 
			DlpOverrideHelper.DlpOverrideResult.Overridden => SPPolicyTipUserActionResult.Overridden, 
			DlpOverrideHelper.DlpOverrideResult.FalsePositiveReportedAndOverridden => SPPolicyTipUserActionResult.FalsePositiveReportedAndOverridden, 
			_ => throw new NotSupportedException(string.Concat(overrideResult, " is not supported for override result!")), 
		};
	}
}
