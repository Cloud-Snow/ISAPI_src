namespace Microsoft.SharePoint.Administration;

public sealed class SPSiteCollectionAddParameters
{
	public SPSiteSubscription SiteSubscription { get; set; }

	public string SiteUrl { get; set; }

	public string Title { get; set; }

	public string Description { get; set; }

	public uint LCID { get; set; }

	public int CompatibilityLevel { get; set; }

	public string WebTemplate { get; set; }

	public string OwnerLogin { get; set; }

	public string OwnerName { get; set; }

	public string OwnerEmail { get; set; }

	public string SecondaryContactLogin { get; set; }

	public string SecondaryContactName { get; set; }

	public string SecondaryContactEmail { get; set; }

	public string DatabaseServer { get; set; }

	public string DatabaseName { get; set; }

	public string UserName { get; set; }

	public string Password { get; set; }

	public string QuotaTemplate { get; set; }

	public bool UseHostHeaderAsSiteName { get; set; }

	public bool CreateFromSiteMaster { get; set; }

	public SPContentDatabase ContentDatabase { get; set; }

	public string DenyPermMaskGroupId { get; set; }

	public bool ShareByEmailEnabled { get; set; }

	internal string SSCRootWebUrl { get; set; }

	internal bool OverrideCompatibilityRestriction { get; set; }

	internal bool CreatingSiteMaster { get; set; }

	internal bool EffectiveCreateFromSiteMaster { get; set; }
}
