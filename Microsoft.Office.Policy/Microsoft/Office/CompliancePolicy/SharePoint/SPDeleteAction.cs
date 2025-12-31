using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPDeleteAction : Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action
{
	public const string ActionName = "RetentionExpire";

	public override string Name => "RetentionExpire";

	public SPDeleteAction()
		: base(new List<Argument>())
	{
	}

	protected override ExecutionControl OnExecute(PolicyEvaluationContext context)
	{
		return Delete(context, recycle: false);
	}

	public static ExecutionControl Delete(PolicyEvaluationContext context, bool recycle)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.SourceItem == null)
		{
			throw new ArgumentNullException("SourceItem");
		}
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		ULS.SendTraceTag(4206812u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Component={0} Begin SPDeleteAction.OnExecute for item {1}", "IPSiteLevelPolicy", context.SourceItem.Id);
		using (new SPMonitoredScope("SPDeleteAction:OnExecute"))
		{
			if (!(context.SourceItem is SPListItemComplianceItem sPListItemComplianceItem))
			{
				throw new PolicyEvaluationPermanentException("SPDeleteAction can be invoked only on SPListItemPolicyItem");
			}
			if (sPListItemComplianceItem.ListItem == null)
			{
				throw new PolicyEvaluationPermanentException("Unable to retrieve List Item from SPListItemPolicyItem");
			}
			Guid guid = ((sPListItemComplianceItem.ListItem.ParentList.ParentWeb.Site.SiteSubscription != null) ? sPListItemComplianceItem.ListItem.ParentList.ParentWeb.Site.SiteSubscription.Id.Id : Guid.Empty);
			if (sPListItemComplianceItem.Parent.Parent.IsOnHold)
			{
				ULS.SendTraceTag(4206813u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Component={0} Skip Policy Action for item {1} since web is on hold", "IPSiteLevelPolicy", context.SourceItem.Id);
				return ExecutionControl.Execute;
			}
			if (Records.IsRecord(sPListItemComplianceItem.ListItem) || Records.IsOnHold(sPListItemComplianceItem.ListItem))
			{
				ULS.SendTraceTag(4206814u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Component={0} Skip Policy Action for item {1} since item is record or on hold", "IPSiteLevelPolicy", context.SourceItem.Id);
				return ExecutionControl.Execute;
			}
			if (!SPComplianceUtility.IsSiteLevelPolicyEnableDeleteFlightEnabled(sPListItemComplianceItem.ListItem.Web.Site))
			{
				ULS.SendTraceTag(4764114u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Not performing Delete / Recycle as IPSiteLevelPolicyEnforceDelete flight is not enabled");
			}
			else
			{
				try
				{
					SPFolder folder = sPListItemComplianceItem.ListItem.Folder;
					if (folder != null)
					{
						ULS.SendTraceTag(8915099u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Tenant={0};Component={1}; Skip Policy Action for item {2} since it is a folder.", guid, "IPSiteLevelPolicy", context.SourceItem.Id);
						return ExecutionControl.Execute;
					}
					ULS.SendTraceTag(6927951u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Tenant={0};Component={1}; Deleting item {2}.", guid, "IPSiteLevelPolicy", context.SourceItem.Id);
					SPFile file = sPListItemComplianceItem.ListItem.File;
					if (file != null && file.CheckOutType != SPFile.SPCheckOutType.None)
					{
						file.UndoCheckOut();
					}
					if (recycle)
					{
						if (file != null)
						{
							file.Recycle();
						}
						else
						{
							sPListItemComplianceItem.ListItem.Recycle();
						}
					}
					else if (file != null)
					{
						file.Delete();
					}
					else
					{
						sPListItemComplianceItem.ListItem.Delete();
					}
					sPListItemComplianceItem.IsDeleted = true;
				}
				catch (Exception ex)
				{
					stopwatch.Stop();
					ULS.SendTraceTag(4206815u, ULSCat.msoulscat_DLC_PerfOptics, ULSTraceLevel.Unexpected, "Tenant={0};Component={1}; Error executing Delete Action on item {2}. Exception: {3}. Execution time={4}", guid, "IPSiteLevelPolicy", sPListItemComplianceItem.ListItem.Url, ex, stopwatch.ElapsedMilliseconds);
				}
			}
		}
		stopwatch.Stop();
		ULS.SendTraceTag(4206816u, ULSCat.msoulscat_DLC_PerfOptics, ULSTraceLevel.Medium, OpticsUtility.GeneratePerfLog("IPSiteLevelPolicy", "SPDeleteAction", "Delete", (int)stopwatch.ElapsedMilliseconds, string.Format(CultureInfo.InvariantCulture, "End SPDeleteAction.OnExecute for item {0}", new object[1] { context.SourceItem.Id })));
		return ExecutionControl.SkipAll;
	}
}
