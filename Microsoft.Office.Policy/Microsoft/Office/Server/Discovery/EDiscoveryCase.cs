using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Discovery;

internal class EDiscoveryCase : BaseCase
{
	private List<Export> m_exports;

	private Dictionary<int, SavedSearch> savedSearches;

	private Dictionary<string, bool> savedSearchNames;

	private SPList caseClosedList;

	private SPListItem caseClosedItem;

	internal override bool CaseClosed => ProjectPolicyItemListUtility.GetProjectIsClosedProperty(CaseClosedItem);

	internal override DateTime ClosedDate
	{
		get
		{
			if (CloseDate.HasValue)
			{
				return CloseDate.Value;
			}
			return DateTime.MinValue;
		}
	}

	internal override DateTime? CloseDate => ProjectPolicyItemListUtility.GetProjectCloseDateProperty(CaseClosedItem);

	internal override SPContentTypeId SourceGroupContentTypeId => DlcContentTypeIds.SourceGroup;

	internal override SPContentTypeId LocationContentTypeId => DlcContentTypeIds.Location;

	internal override IDictionary<int, SavedSearch> SavedSearchesDictionary
	{
		get
		{
			EnsureSavedSearches();
			return savedSearches;
		}
	}

	internal override SavedSearchCollection SavedSearches
	{
		get
		{
			EnsureSavedSearches();
			return new SavedSearchCollection(savedSearches.Values.ToList().AsReadOnly());
		}
	}

	internal override ExportCollection Exports
	{
		get
		{
			EnsureExports();
			return new ExportCollection(m_exports.AsReadOnly());
		}
	}

	internal override SPList ExportsList => EcmCommonUrls.GetList(base.CaseWeb, EcmCommonUrls.Id.EDiscoveryExportsList);

	internal override SPList SavedSearchesList => EcmCommonUrls.GetList(base.CaseWeb, EcmCommonUrls.Id.EDiscoverySavedSearchesList);

	private SPListItem CaseClosedItem
	{
		get
		{
			if (caseClosedItem == null)
			{
				caseClosedItem = ProjectPolicyItemListUtility.GetProjectPolicyItemWithProjectWebGuid(CaseClosedList, base.CaseWeb.ID);
			}
			return caseClosedItem;
		}
	}

	private SPList CaseClosedList
	{
		get
		{
			if (caseClosedList == null)
			{
				bool catchAccessDeniedException = base.CaseWeb.Site.CatchAccessDeniedException;
				base.CaseWeb.Site.CatchAccessDeniedException = false;
				try
				{
					caseClosedList = ProjectPolicyItemListUtility.GetProjectPolicyItemList(base.CaseWeb.Site);
					if (caseClosedList == null)
					{
						SPSecurity.RunWithElevatedPrivileges(delegate
						{
							using SPSite site = new SPSite(base.CaseWeb.Site.ID);
							caseClosedList = ProjectPolicyItemListUtility.GetProjectPolicyItemList(site);
						});
					}
				}
				finally
				{
					base.CaseWeb.Site.CatchAccessDeniedException = catchAccessDeniedException;
				}
			}
			return caseClosedList;
		}
	}

	private IDictionary<string, bool> SavedSearchNamesDictionary
	{
		get
		{
			EnsureSavedSearches();
			return savedSearchNames;
		}
	}

	internal EDiscoveryCase(SPWeb web, Case parent)
		: base(web, parent)
	{
		SPFeature sPFeature = web.Features[DlcFeatureIds.EDiscoveryCaseResources];
		SPFeature sPFeature2 = web.Features[DlcFeatureIds.EDiscoveryDataLossPrevention];
		if (sPFeature == null && sPFeature2 == null)
		{
			throw new ArgumentException("feature");
		}
	}

	internal override void CloseCase()
	{
		ProjectPolicyItemListUtility.CloseProject(base.CaseWeb, CaseClosedItem);
	}

	internal override void CloseCase(DateTime closeDate)
	{
		CaseClosedItem[ProjectPolicyFieldNames.ProjectCloseDate] = closeDate;
		CaseClosedItem.Update();
	}

	internal override void OpenCase()
	{
		ProjectPolicyItemListUtility.OpenProject(base.CaseWeb, CaseClosedItem);
	}

	internal override Source CreateMailbox()
	{
		return CreateSource(DlcContentTypeIds.Mailbox, SourceType.Exchange);
	}

	internal override IList<int> CreateMailboxesFromSourceValidation(SourceValidation validator, bool createCustodians, bool expandGroupMembership)
	{
		if (validator.IsLocation)
		{
			throw new InvalidOperationException("Can only create mailboxes with mailbox source validation");
		}
		List<int> list = new List<int>();
		if (validator.IsValid)
		{
			if (validator.IsMembershipGroup && expandGroupMembership)
			{
				IList<SourceValidation> membership = Source.GetMembership(base.Parent, validator);
				foreach (SourceValidation item in membership)
				{
					list.AddRange(CreateMailboxesFromSourceValidation(item, createCustodians, expandGroupMembership));
				}
			}
			else
			{
				if (!TryGetSourceByContainerId(validator.ContainerId, out var source))
				{
					source = CreateMailbox();
					source.SetSourceType(validator.SourceType);
					source.ContainerId = validator.ContainerId;
					source.DisplayId = validator.SmtpAddress;
					source.IsMembershipGroup = validator.IsMembershipGroup;
					if (createCustodians)
					{
						SPUser sPUser = null;
						try
						{
							sPUser = base.CaseWeb.EnsureUser(validator.SmtpAddress);
						}
						catch (SPException)
						{
							sPUser = null;
						}
						bool flag = false;
						string text = validator.Title;
						Custodian custodian;
						if (sPUser != null)
						{
							if (!TryGetCustodianByName(sPUser.LoginName, sPUser, out custodian, out var nameExists))
							{
								TryGetCustodianByName(sPUser.Name, sPUser, out custodian, out nameExists);
								if (nameExists)
								{
									flag = true;
									text = Utility.GetFormatedResxResourceString(base.CaseWeb, "$Resources:dlccore,EDiscoveryUniqueCustodianName;", sPUser.Name, validator.SmtpAddress);
								}
								else
								{
									flag = true;
									text = sPUser.Name;
								}
							}
						}
						else
						{
							text = validator.Title;
							if (!TryGetCustodianByName(text, null, out custodian, out var nameExists2))
							{
								if (nameExists2)
								{
									text = Utility.GetFormatedResxResourceString(base.CaseWeb, "$Resources:dlccore,EDiscoveryUniqueCustodianName;", text, validator.SmtpAddress);
									if (!TryGetCustodianByName(text, null, out custodian, out nameExists2))
									{
										flag = true;
									}
								}
								else
								{
									flag = true;
								}
							}
						}
						if (flag)
						{
							custodian = CreateCustodian();
							custodian.Name = text;
							if (sPUser != null)
							{
								custodian.LoginName = sPUser.LoginName;
							}
							custodian.Update();
						}
						source.AddCustodian(custodian);
					}
					source.ContainerId = validator.ContainerId;
					source.FederationId = validator.FederationId;
					source.Name = validator.Title;
					source.Update();
				}
				list.Add(source.ItemId);
			}
		}
		return list;
	}

	internal override SavedSearch CreateSavedSearch()
	{
		SPListItem sPListItem = SavedSearchesList.Items.Add();
		sPListItem[SPBuiltInFieldId.ContentTypeId] = DlcContentTypeIds.SavedSearch;
		SavedSearch savedSearch = new SavedSearch(sPListItem);
		savedSearch.SourceManagement = SourceManagementType.AllContent;
		savedSearch.Created += savedSearch_Created;
		savedSearch.Deleting += savedSearch_Deleting;
		return savedSearch;
	}

	internal override Export CreateExport()
	{
		return CreateExport(includeVersions: false, rightsManagement: false, exportStructure: false);
	}

	internal override Export CreateExport(bool includeVersions, bool rightsManagement, bool exportStructure)
	{
		SPListItem sPListItem = ExportsList.Items.Add();
		sPListItem[SPBuiltInFieldId.ContentTypeId] = DlcContentTypeIds.Export;
		Export export = new Export(sPListItem, base.Parent);
		export.Name = string.Empty;
		export.Status = ExportStatus.NotStarted;
		export.RightsManagement = rightsManagement;
		export.IncludeVersions = includeVersions;
		export.ExportStructure = exportStructure;
		return export;
	}

	internal override string GetExportContent(List<int> sourceIds)
	{
		if (sourceIds == null || sourceIds.Count == 0)
		{
			throw new ArgumentNullException("sourceIds");
		}
		SavedSearch savedSearch = CreateSavedSearch();
		savedSearch.SourceManagement = SourceManagementType.Source;
		foreach (int sourceId in sourceIds)
		{
			if (TryGetSourceById(sourceId, out var source))
			{
				savedSearch.AddSource(source);
				continue;
			}
			throw new ArgumentException("sourceIds");
		}
		Export export = CreateExport();
		export.Name = Utility.GetFormatedResxResourceString(base.CaseWeb, "$Resources:dlccore,EDiscoveryErrorExportName;", base.CaseWeb.Name);
		export.IncludeNonSearchableItems = true;
		return export.GetExportContent(savedSearch);
	}

	internal override bool TryGetSavedSearchById(int id, out SavedSearch savedSearch)
	{
		return SavedSearchesDictionary.TryGetValue(id, out savedSearch);
	}

	internal override bool NameExists(string name)
	{
		return SavedSearchNamesDictionary.ContainsKey(name);
	}

	private void EnsureSavedSearches()
	{
		if (savedSearches == null)
		{
			savedSearches = new Dictionary<int, SavedSearch>();
			savedSearchNames = new Dictionary<string, bool>();
			ContentIterator contentIterator = new ContentIterator();
			contentIterator.ProcessListItems(SavedSearchesList, delegate(SPListItem item)
			{
				SavedSearch savedSearch = new SavedSearch(item);
				savedSearches.Add(item.ID, savedSearch);
				savedSearchNames[item.Title] = true;
				savedSearch.Deleting += savedSearch_Deleting;
			}, (SPListItem item, Exception e) => true);
		}
	}

	private void savedSearch_Created(object sender, EventArgs e)
	{
		SavedSearch savedSearch = sender as SavedSearch;
		if (savedSearches != null && savedSearch != null && !savedSearches.ContainsKey(savedSearch.Item.ID))
		{
			savedSearches.Add(savedSearch.Item.ID, savedSearch);
			savedSearchNames[savedSearch.Name] = true;
		}
	}

	private void savedSearch_Deleting(object sender, EventArgs e)
	{
		SavedSearch savedSearch = sender as SavedSearch;
		if (savedSearches != null && savedSearch != null && savedSearches.ContainsKey(savedSearch.Item.ID))
		{
			savedSearches.Remove(savedSearch.Item.ID);
		}
	}

	private void EnsureExports()
	{
		if (m_exports == null)
		{
			m_exports = new List<Export>();
			ContentIterator contentIterator = new ContentIterator();
			contentIterator.ProcessListItems(ExportsList, delegate(SPListItem item)
			{
				Export item2 = new Export(item);
				m_exports.Add(item2);
			}, (SPListItem item, Exception e) => true);
		}
	}
}
