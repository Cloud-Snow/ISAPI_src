using System;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class LroWssAreaPropertyPushdown : LongRunningOperationJob
{
	public delegate bool IsWebInheriting(LroWssAreaPropertyPushdown lro, SPWeb web);

	public delegate void MakeInheritanceChange(LroWssAreaPropertyPushdown lro, SPWeb webToChange, SPWeb parentWeb);

	public delegate void OperationFinished(LroWssAreaPropertyPushdown lro);

	private IsWebInheriting isInheriting;

	private MakeInheritanceChange makeChange;

	private OperationFinished operationFinished;

	private Guid startingAreaId;

	private bool shouldElevate;

	private SPSite startingSite;

	private SPWeb startingWeb;

	private bool operationSuccessful = true;

	public bool ShouldElevate
	{
		get
		{
			return shouldElevate;
		}
		set
		{
			shouldElevate = value;
		}
	}

	internal SPWeb StartingWeb
	{
		get
		{
			if (startingWeb == null)
			{
				startingSite = new SPSite(base.Site.Url);
				startingWeb = startingSite.OpenWeb(startingAreaId);
			}
			return startingWeb;
		}
	}

	public bool OperationSuccessful
	{
		get
		{
			return operationSuccessful;
		}
		set
		{
			operationSuccessful = value;
		}
	}

	private LroWssAreaPropertyPushdown()
	{
	}

	public LroWssAreaPropertyPushdown(PublishingWeb startingArea, IsWebInheriting isInheriting, MakeInheritanceChange makeChange, OperationFinished operationFinished)
	{
		CommonUtilities.ConfirmNotNull(startingArea, "startingArea");
		CommonUtilities.ConfirmNotNull(startingArea.Web, "startingArea.Web");
		startingAreaId = startingArea.Web.ID;
		this.isInheriting = isInheriting;
		this.makeChange = makeChange;
		this.operationFinished = operationFinished;
	}

	private void InternalDoWork()
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		using (sPSite = new SPSite(base.Site.Url))
		{
			using (sPWeb = sPSite.OpenWeb(startingAreaId))
			{
				if (sPWeb != null)
				{
					foreach (SPWeb item in sPWeb.GetSubwebsForCurrentUser())
					{
						PushProperty(sPWeb, item);
					}
					sPWeb.Close();
				}
			}
		}
		operationFinished(this);
	}

	public override void DoWork()
	{
		if (ShouldElevate)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				InternalDoWork();
			});
		}
		else
		{
			InternalDoWork();
		}
	}

	internal void CleanUpStartingWeb()
	{
		if (startingWeb != null)
		{
			startingWeb.Close();
			startingWeb = null;
		}
		if (startingSite != null)
		{
			startingSite.Close();
			startingSite = null;
		}
	}

	private void PushProperty(SPWeb parentWeb, SPWeb subWeb)
	{
		if (base.IsStatusUpdateNeeded)
		{
			UpdateStatus();
		}
		if (isInheriting(this, subWeb))
		{
			makeChange(this, subWeb, parentWeb);
			foreach (SPWeb item in subWeb.GetSubwebsForCurrentUser())
			{
				PushProperty(subWeb, item);
			}
		}
		subWeb.Close();
	}
}
