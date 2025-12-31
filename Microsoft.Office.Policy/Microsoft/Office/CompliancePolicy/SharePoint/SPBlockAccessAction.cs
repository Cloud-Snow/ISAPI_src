using System;
using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPBlockAccessAction : BlockAccessAction
{
	public override bool IsUnExecutable => true;

	public SPBlockAccessAction(List<Argument> arguments, string externalName = null)
		: base(arguments, externalName)
	{
	}

	protected override ExecutionControl OnExecute(PolicyEvaluationContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		context.TraceAndLogInformation("BlockAccess action OnExecute for item [{0}]", context.SourceItem.Id);
		try
		{
			SPComplianceUtility.GetSpWeb(context, out var spItem);
			if (spItem.IsRestricted)
			{
				ULS.SendTraceTag(6836764u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPBlockAccessAction.OnExecute :: Attempted to restrict an item that was already restricted.  Item id: {0}", context.SourceItem.Id);
			}
			else
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
				{
					spItem.SetAccessRestriction(restrictAccess: true);
				}
			}
			return ExecutionControl.Execute;
		}
		catch (SPException innerException)
		{
			throw new PolicyEvaluationTransientException("SPBlockAccessAction.OnExecute :: exception calling SPListItem.SetAccessRestriction(true).", innerException, isPerObjectException: true);
		}
	}

	protected override ExecutionControl OnUnExecute(PolicyEvaluationContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		context.TraceAndLogInformation("BlockAccess action OnUnExecutefor item [{0}]", context.SourceItem.Id);
		try
		{
			SPComplianceUtility.GetSpWeb(context, out var spItem);
			if (spItem.IsRestricted)
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
				{
					spItem.SetAccessRestriction(restrictAccess: false);
				}
			}
			else
			{
				ULS.SendTraceTag(6836765u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPBlockAccessAction.OnUnExecute :: Attempted unrestrict an item that was not restricted.  Item id: {0}", context.SourceItem.Id);
			}
			return ExecutionControl.Execute;
		}
		catch (SPException innerException)
		{
			throw new PolicyEvaluationTransientException("SPBlockAccessAction.OnUnExecute :: exception calling SPListItem.SetAccessRestriction(false).", innerException, isPerObjectException: true);
		}
	}
}
