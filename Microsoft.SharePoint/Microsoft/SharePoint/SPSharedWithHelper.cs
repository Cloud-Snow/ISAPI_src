using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Web.Script.Serialization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal static class SPSharedWithHelper
{
	internal enum SharedWithFieldUpdateActions
	{
		Add,
		Remove
	}

	private class SharedUser
	{
		public DateTime DateTime { get; set; }

		public string LoginName { get; set; }

		public SharedUser()
		{
		}

		public SharedUser(DateTime dateTime, string loginName)
		{
			DateTime = dateTime;
			LoginName = loginName;
		}
	}

	private const string SharedWithFieldIDString = "{EF991A83-108D-4407-8EE5-CCC0C3D836B9}";

	private const string SharedWithFieldSchema = "<Field\r\n                ID=\"{EF991A83-108D-4407-8EE5-CCC0C3D836B9}\"\r\n                Type=\"UserMulti\"\r\n                DisplayName=\"$Resources:core,SharedWithFieldDisplayName;\"\r\n                Mult=\"TRUE\"\r\n                Name=\"SharedWithUsers\"\r\n                StaticName=\"SharedWithUsers\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />";

	private const string SharedWithDetailsFieldIDString = "{D3C9CAF7-044C-4C71-AE64-092981E54B33}";

	private const string SharedWithDetailsFieldSchema = "<Field\r\n                ID=\"{D3C9CAF7-044C-4C71-AE64-092981E54B33}\"\r\n                Type=\"Note\"\r\n                DisplayName=\"$Resources:core,SharedWithDetailsFieldDisplayName;\"\r\n                Name=\"SharedWithDetails\"\r\n                StaticName=\"SharedWithDetails\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />";

	private const string SharingHintHashFieldIDString = "{89A0FBBC-67B4-40BD-8C9A-386B325AB4CA}";

	private const string SharingHintHashFieldSchema = "<Field\r\n                ID=\"{89A0FBBC-67B4-40BD-8C9A-386B325AB4CA}\"\r\n                Type=\"Text\"\r\n                DisplayName=\"$Resources:core,SharingHintHashFieldDisplayName\"\r\n                Name=\"SharingHintHash\"\r\n                StaticName=\"SharingHintHash\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n                Hidden=\"TRUE\"\r\n            />";

	private const string LastSharedByUserFieldIDString = "{725E8DC4-EE43-488A-94FA-85A380AA1302}";

	private const string LastSharedByUserFieldSchema = "<Field\r\n                ID=\"{725E8DC4-EE43-488A-94FA-85A380AA1302}\"\r\n                Type=\"Note\"\r\n                DisplayName=\"$Resources:core,LastSharedByUserFieldDisplayName;\"\r\n                Name=\"LastSharedByUser\"\r\n                StaticName=\"LastSharedByUser\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />";

	private const string LastSharedByTimeFieldIDString = "{E954460E-4AC3-463A-A9C4-BF9E55564E24}";

	private const string LastSharedByTimeFieldSchema = "<Field\r\n                ID=\"{E954460E-4AC3-463A-A9C4-BF9E55564E24}\"\r\n                Type=\"DateTime\"\r\n                DisplayName=\"$Resources:core,LastSharedByTimeFieldDisplayName;\"\r\n                Name=\"LastSharedByTime\"\r\n                StaticName=\"LastSharedByTime\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />";

	private static readonly Guid SharedWithFieldID = new Guid("{EF991A83-108D-4407-8EE5-CCC0C3D836B9}");

	private static readonly Guid SharedWithDetailsFieldID = new Guid("{D3C9CAF7-044C-4C71-AE64-092981E54B33}");

	private static readonly Guid SharingHintHashFieldID = new Guid("{89A0FBBC-67B4-40BD-8C9A-386B325AB4CA}");

	private static readonly Guid LastSharedByUserFieldID = new Guid("{725E8DC4-EE43-488A-94FA-85A380AA1302}");

	private static readonly Guid LastSharedByTimeFieldID = new Guid("{E954460E-4AC3-463A-A9C4-BF9E55564E24}");

	internal static SPFieldUserValueCollection AddPrincipalsToSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals)
	{
		List<string> newlyAddedLoginNames = null;
		return AddPrincipalsToSharedWithField(web, target, principals, out newlyAddedLoginNames);
	}

	internal static SPFieldUserValueCollection AddPrincipalsToSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals, out List<string> newlyAddedLoginNames)
	{
		return UpdatePrincipalsToSharedWithField(web, target, principals, SharedWithFieldUpdateActions.Add, out newlyAddedLoginNames);
	}

	internal static SPFieldUserValueCollection AddPrincipalsToSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals, out List<string> newlyAddedLoginNames, out List<string> guestUserLoginNames)
	{
		return UpdatePrincipalsToSharedWithField(web, target, principals, SharedWithFieldUpdateActions.Add, out newlyAddedLoginNames, out guestUserLoginNames);
	}

	internal static SPFieldUserValueCollection RemovePrincipalsFromSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals)
	{
		return UpdatePrincipalsToSharedWithField(web, target, principals, SharedWithFieldUpdateActions.Remove);
	}

	internal static SPFieldUserValueCollection UpdatePrincipalsToSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals, SharedWithFieldUpdateActions updateAction)
	{
		List<string> addedLoginNames = null;
		return UpdatePrincipalsToSharedWithField(web, target, principals, updateAction, out addedLoginNames);
	}

	private static void UpdateSharedWithDetailsAndLastSharedByFields(SPWeb web, SPListItem targetItem, string sharedWithDetailsFieldInternalName, List<string> addedLoginNames, List<string> removedLoginNames, string lastSharedByUserFieldInternalName, string lastSharedByTimeFieldInternalName, bool updateLastSharedByFields, ref bool bItemUpdated)
	{
		Dictionary<string, SharedUser> dictionary = null;
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		try
		{
			dictionary = javaScriptSerializer.Deserialize<Dictionary<string, SharedUser>>(targetItem.SharedWithDetails);
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, SharedUser>();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7094492u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Monitorable, "SPSharedWithHelper.UpdateSharedWithDetailsAndLastSharedByFields: Deserialize Failure: {0} - JSON: {1}\n", ex.Message, targetItem.SharedWithDetails);
			return;
		}
		string currentUserLoginName = SPUtility.GetCurrentUserLoginName(web);
		DateTime dateTime = DateTime.Now.ToUniversalTime();
		foreach (string addedLoginName in addedLoginNames)
		{
			dictionary[addedLoginName] = new SharedUser(dateTime, currentUserLoginName);
		}
		foreach (string removedLoginName in removedLoginNames)
		{
			dictionary.Remove(removedLoginName);
		}
		if (addedLoginNames.Count > 0 || removedLoginNames.Count > 0)
		{
			targetItem[sharedWithDetailsFieldInternalName] = javaScriptSerializer.Serialize(dictionary);
			bItemUpdated = true;
			ULS.SendTraceTag(7094493u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.UpdateSharedWithDetailsAndLastSharedByFields: Successfully updated the 'SharedWithDetails' column for list item '{0}' under site '{1}'.", targetItem.Url, web.Url);
		}
		if (updateLastSharedByFields && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.IPDlpLastSharedByTesting))
		{
			IOrderedEnumerable<SharedUser> source = dictionary.Values.OrderByDescending((SharedUser sharer) => sharer.DateTime);
			SharedUser sharedUser = source.First();
			targetItem[lastSharedByUserFieldInternalName] = sharedUser.LoginName;
			targetItem[lastSharedByTimeFieldInternalName] = sharedUser.DateTime;
			bItemUpdated = true;
			ULS.SendTraceTag(8704153u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.UpdateSharedWithDetailsAndLastSharedByFields: Successfully updated the 'LastSharedByUser' and 'LastSharedByTime' columns for list item '{0}' under site '{1}'.", targetItem.Url, web.Url);
		}
	}

	private static void SetListItemValue(SPWeb web, SPListItem targetListItem)
	{
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.EditListItems))
		{
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SignInFromAnonLink))
			{
				bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
				try
				{
					web.AllowUnsafeUpdates = true;
					targetListItem.SystemUpdate();
					return;
				}
				finally
				{
					web.AllowUnsafeUpdates = allowUnsafeUpdates;
				}
			}
			targetListItem.SystemUpdate();
		}
	}

	internal static SPFieldUserValueCollection UpdatePrincipalsToSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals, SharedWithFieldUpdateActions updateAction, out List<string> addedLoginNames)
	{
		List<string> guestUserLoginNames = null;
		return UpdatePrincipalsToSharedWithField(web, target, principals, updateAction, out addedLoginNames, out guestUserLoginNames);
	}

	internal static SPFieldUserValueCollection UpdatePrincipalsToSharedWithField(SPWeb web, SPSecurableObject target, IEnumerable<SPPrincipal> principals, SharedWithFieldUpdateActions updateAction, out List<string> addedLoginNames, out List<string> guestUserLoginNames)
	{
		SPFieldUserValueCollection result = null;
		addedLoginNames = new List<string>();
		List<string> list = new List<string>();
		guestUserLoginNames = new List<string>();
		SPListItem sPListItem = target as SPListItem;
		bool bItemUpdated = false;
		if (sPListItem != null && DoesListSupportSharedWithColumn(sPListItem.ParentList))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("AddPrincipalsToSharedWithField", TaggingUtilities.ReserveTag(7094494u), TaggingUtilities.ReserveTag(7094529u), TaggingUtilities.ReserveTag(8941981u));
			ULS.SendTraceTag(7094495u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Monitorable, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Started SharedWithMe monitoring scope");
			SPFieldUserValueCollection sPFieldUserValueCollection = null;
			int num = -1;
			int i = 0;
			for (int num2 = 10; i < num2; i++)
			{
				sPFieldUserValueCollection = null;
				ULS.SendTraceTag(8996880u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Attempt {0} to update principals", i);
				try
				{
					if (i > 0)
					{
						sPListItem = RefreshListItem(web, sPListItem);
					}
					if (EnsureSharedWithRelatedFieldsOnList(sPListItem.ParentList, out var sharedWithFieldInternalName, out var sharedWithDetailsFieldInternalName, out var sharingHintHashFieldInternalName, out var lastSharedByUserFieldInternalName, out var lastSharedByTimeFieldInternalName))
					{
						sPListItem = RefreshListItem(web, sPListItem);
					}
					if (!string.IsNullOrEmpty(sharedWithFieldInternalName))
					{
						object obj = sPListItem[sharedWithFieldInternalName];
						sPFieldUserValueCollection = ((obj != null) ? (obj as SPFieldUserValueCollection) : new SPFieldUserValueCollection());
						if (sPFieldUserValueCollection == null)
						{
							string text = obj as string;
							if (!string.IsNullOrEmpty(text))
							{
								sPFieldUserValueCollection = new SPFieldUserValueCollection(sPListItem.ParentList.ParentWeb, text);
							}
						}
						if (sPFieldUserValueCollection == null)
						{
							string text2 = $"SPSharedWithHelper.AddPrincipalsToSharedWithField: Cannot update the 'SharedWith' column for list item '{sPListItem.Url}' under site '{web.Url}' because the 'SharedWith' column is invalid.";
							ULS.SendTraceTag(7094496u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, text2);
							if (i == num2 - 1)
							{
								sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8941983u), text2);
							}
						}
						else
						{
							num = sPFieldUserValueCollection.Count;
							if (principals != null)
							{
								foreach (SPPrincipal principal in principals)
								{
									int num3 = IndexOfPrincipalInUserCollection(sPFieldUserValueCollection, principal);
									bool flag = num3 > -1;
									bool flag2 = false;
									if (principal.PrincipalType == SPPrincipalType.User || principal.PrincipalType == SPPrincipalType.SecurityGroup)
									{
										if (!flag && updateAction == SharedWithFieldUpdateActions.Add)
										{
											if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU28))
											{
												ULS.SendTraceTag(9197079u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Attempting to add to the 'SharedWith' column for list item '{0}' under site '{1}'. SPPrincipleType='{2}'. LoginName=<name>'{3}'</name>", sPListItem.Url, web.Url, principal.PrincipalType, principal.LoginName);
											}
											else
											{
												ULS.SendTraceTag(7094497u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Attempting to add to the 'SharedWith' column for list item '{0}' under site '{1}'. SPPrincipleType='{2}.'", sPListItem.Url, web.Url, principal.PrincipalType);
											}
											sPFieldUserValueCollection.Add(new SPFieldUserValue(web, principal.ID, principal.Name));
											addedLoginNames.Add(principal.LoginName);
											flag2 = true;
											if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU28) && principal.PrincipalType == SPPrincipalType.User)
											{
												SPUser sPUser = (SPUser)principal;
												if (sPUser != null && sPUser.IsShareByEmailGuestUser)
												{
													guestUserLoginNames.Add(sPUser.LoginName);
												}
											}
										}
										else if (flag && updateAction == SharedWithFieldUpdateActions.Remove)
										{
											ULS.SendTraceTag(7094498u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Attempting to remove from the 'SharedWith' column for list item '{0}' under site '{1}'. SPPrincipleType='{2}.'", sPListItem.Url, web.Url, principal.PrincipalType);
											sPFieldUserValueCollection.RemoveAt(num3);
											flag2 = true;
											list.Add(principal.LoginName);
										}
									}
									if (!flag2)
									{
										ULS.SendTraceTag(7094499u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Skipping updating the 'SharedWith' column for list item '{0}' under site '{1}'. SPPrincipleType='{2}'. UserCollectionContainsPrincipal='{3}'.", sPListItem.Url, web.Url, principal.PrincipalType, flag);
									}
								}
							}
							if (num != sPFieldUserValueCollection.Count)
							{
								bItemUpdated = true;
							}
							ULS.SendTraceTag(7094528u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Finished configuring changes for SharedWith column");
						}
					}
					else
					{
						string text3 = $"SPSharedWithHelper.AddPrincipalsToSharedWithField: Cannot update the 'SharedWith' column for list item '{sPListItem.Url}' under site '{web.Url}' because the 'SharedWith' column could not be added to the list.";
						ULS.SendTraceTag(7094530u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, text3);
						if (i == num2 - 1)
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8941984u), text3);
						}
					}
					if (!string.IsNullOrEmpty(sharedWithDetailsFieldInternalName))
					{
						try
						{
							if (!string.IsNullOrEmpty(lastSharedByUserFieldInternalName) && !string.IsNullOrEmpty(lastSharedByTimeFieldInternalName))
							{
								UpdateSharedWithDetailsAndLastSharedByFields(web, sPListItem, sharedWithDetailsFieldInternalName, addedLoginNames, list, lastSharedByUserFieldInternalName, lastSharedByTimeFieldInternalName, updateLastSharedByFields: true, ref bItemUpdated);
							}
							else
							{
								UpdateSharedWithDetailsAndLastSharedByFields(web, sPListItem, sharedWithDetailsFieldInternalName, addedLoginNames, list, lastSharedByUserFieldInternalName, lastSharedByTimeFieldInternalName, updateLastSharedByFields: false, ref bItemUpdated);
							}
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(7094531u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Monitorable, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Cannot update the 'SharedWithDetails' and 'LastSharedBy*' columns for list item '{0}' under site '{1}' because of an unexpected exception. Details: {2}", sPListItem.Url, web.Url, ex);
						}
					}
					if (!string.IsNullOrEmpty(sharingHintHashFieldInternalName))
					{
						try
						{
							string newHash;
							SPFieldUserValueCollection sPFieldUserValueCollection2 = RemovePermRevokedUsers(web, sPListItem, sharingHintHashFieldInternalName, sPFieldUserValueCollection, out newHash);
							if (sPFieldUserValueCollection2 != null && !string.IsNullOrEmpty(newHash))
							{
								sPListItem[sharingHintHashFieldInternalName] = newHash;
								sPFieldUserValueCollection = sPFieldUserValueCollection2;
								bItemUpdated = true;
							}
						}
						catch (Exception ex2)
						{
							ULS.SendTraceTag(7094532u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Monitorable, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Cannot update the 'SharingHintHash' column for list item '{0}' under site '{1}' because of an unexpected exception. Details: {2}", sPListItem.Url, web.Url, ex2);
						}
					}
					if (bItemUpdated)
					{
						sPListItem[sharedWithFieldInternalName] = sPFieldUserValueCollection;
						SetListItemValue(web, sPListItem);
						ULS.SendTraceTag(7094533u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Successfully updated the 'SharedWith' column for list item '{0}' under site '{1}'. The SharedWith user count went from '{2}' to '{3}' users.", sPListItem.Url, web.Url, num, sPFieldUserValueCollection.Count);
					}
					if (sPFieldUserValueCollection != null)
					{
						result = sPFieldUserValueCollection;
						Dictionary<string, object> dictionary = new Dictionary<string, object>();
						dictionary["RetryCount"] = i;
						sPReliabilityMonitor.Success(dictionary);
						break;
					}
				}
				catch (COMException ex3)
				{
					ULS.SendTraceTag(7094534u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.AddPrincipalsToSharedWithField: [Attempt {0} of {1}]: Failed to update SharedWithMe column for list item {2}' under site '{3}': {4}.", i + 1, num2, sPListItem.Url, web.Url, ex3);
					if (i == num2 - 1)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8941985u), "SPSharedWithHelper.AddPrincipalsToSharedWithField: COMException when trying to update SharedWithMeColumn");
						throw;
					}
				}
				catch (SPConcurrencyException ex4)
				{
					ULS.SendTraceTag(7094535u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Cannot update the 'SharedWith' column for list item '{0}' under site '{1}' because of an SPConcurrencyException exception. Details: {2}", sPListItem.Url, web.Url, ex4);
					if (i == num2 - 1)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8941986u), "SPSharedWithHelper.AddPrincipalsToSharedWithField: SPConcurrencyException when trying to update SharedWithMeColumn");
					}
				}
				catch (Exception ex5)
				{
					ULS.SendTraceTag(7094536u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "SPSharedWithHelper.AddPrincipalsToSharedWithField: Cannot update the 'SharedWith' column for list item '{0}' under site '{1}' because of an unexpected exception. Details: {2}", sPListItem.Url, web.Url, ex5);
					if (i == num2 - 1)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8941987u), "SPSharedWithHelper.AddPrincipalsToSharedWithField: Exception when trying to update SharedWithMeColumn");
					}
				}
			}
		}
		return result;
	}

	private static SPFieldUserValueCollection RemovePermRevokedUsers(SPWeb web, SPSecurableObject target, string sharingHintHashFieldInternalName, SPFieldUserValueCollection cachedSharedWithUsers, out string newHash)
	{
		newHash = null;
		if (web == null || target == null || cachedSharedWithUsers == null)
		{
			return null;
		}
		SPObjectSharingInformation objectSharingInformationInternal = SPObjectSharingInformation.GetObjectSharingInformationInternal(target, excludeCurrentUser: true, excludeSiteAdmin: false, excludeSecurityGroups: false, retrieveAnonymousLinks: true, retrieveUserInfoDetails: true, checkForAccessRequests: true, retrievePermissionLevels: true, forceRetrievePermissionLevels: false, updateSharedWithColumn: false);
		List<SPObjectSharingInformationUser> sharedWithUsers = objectSharingInformationInternal.GetSharedWithUsers();
		SPListItem sPListItem = target as SPListItem;
		if (cachedSharedWithUsers.Count == 0 && sharedWithUsers.Count == 0)
		{
			return null;
		}
		newHash = SPSharingHintHelper.GetNewHashIfDirty(sPListItem, cachedSharedWithUsers, sharedWithUsers, sharingHintHashFieldInternalName);
		if (string.IsNullOrEmpty(newHash))
		{
			return null;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("RemovePermRevokedUsers", TaggingUtilities.ReserveTag(7094537u), TaggingUtilities.ReserveTag(7094538u), TaggingUtilities.ReserveTag(7094539u));
		for (int i = 0; i < cachedSharedWithUsers.Count; i++)
		{
			SPUser _user = cachedSharedWithUsers[i].User;
			try
			{
				if (!sharedWithUsers.Exists((SPObjectSharingInformationUser user) => user.ID == _user.ID) && !web.Site.Owner.Equals(_user) && !_user.IsSiteAdmin)
				{
					SPReliabilityMonitorBase.WriteStartTag(7094540u, "Check if user has permission", null, default(Guid), SPLogType.Diagnostic);
					if (!sPListItem.DoesUserHavePermissions(_user, SPBasePermissions.ViewListItems))
					{
						cachedSharedWithUsers.RemoveAt(i--);
					}
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7094541u), ex);
				throw;
			}
		}
		sPReliabilityMonitor.Success();
		return cachedSharedWithUsers;
	}

	private static SPListItem RefreshListItem(SPWeb web, SPListItem targetListItem)
	{
		web.Invalidate();
		Guid listId;
		SPListItem result = (SPListItem)web.GetObjectForUrl(SPUrlUtility.CombineUrl(web.Url, targetListItem.Url), bExpandQuery: true, out listId);
		ULS.SendTraceTag(8941982u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.RefreshListItem: Updating targetListItem with most recent object");
		return result;
	}

	private static bool EnsureFieldOnListInternal(SPList list, SPField siteColumn, out string fieldInternalName)
	{
		bool result = false;
		SPWeb parentWeb = list.ParentWeb;
		fieldInternalName = null;
		if (siteColumn != null)
		{
			SPField fieldById = list.Fields.GetFieldById(siteColumn.Id, bThrowException: false);
			if (fieldById == null)
			{
				ULS.SendTraceTag(7094542u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.EnsureSharedWithFieldOnList: Cannot find the '{0}' column on list '{1}' under site '{2}', will attempt to add it from available site column", siteColumn.Title, list.Title, list.ParentWeb.Url);
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ManageLists))
				{
					bool allowUnsafeUpdates = parentWeb.AllowUnsafeUpdates;
					try
					{
						parentWeb.AllowUnsafeUpdates = true;
						fieldInternalName = list.Fields.Add(siteColumn);
						list.Update();
						result = true;
					}
					finally
					{
						parentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
					}
				}
			}
			else
			{
				fieldInternalName = fieldById.InternalName;
			}
		}
		return result;
	}

	private static bool EnsureSharedWithRelatedFieldsOnList(SPList list, out string sharedWithFieldInternalName, out string sharedWithDetailsFieldInternalName, out string sharingHintHashFieldInternalName, out string lastSharedByUserFieldInternalName, out string lastSharedByTimeFieldInternalName)
	{
		bool flag = false;
		sharedWithFieldInternalName = null;
		sharedWithDetailsFieldInternalName = null;
		sharingHintHashFieldInternalName = null;
		lastSharedByUserFieldInternalName = null;
		lastSharedByTimeFieldInternalName = null;
		try
		{
			SPWeb parentWeb = list.ParentWeb;
			SPField siteColumn = EnsureFieldOnWeb(parentWeb, SharedWithFieldID, "<Field\r\n                ID=\"{EF991A83-108D-4407-8EE5-CCC0C3D836B9}\"\r\n                Type=\"UserMulti\"\r\n                DisplayName=\"$Resources:core,SharedWithFieldDisplayName;\"\r\n                Mult=\"TRUE\"\r\n                Name=\"SharedWithUsers\"\r\n                StaticName=\"SharedWithUsers\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />", "SharedWithUsers");
			flag = EnsureFieldOnListInternal(list, siteColumn, out sharedWithFieldInternalName);
			SPField siteColumn2 = EnsureFieldOnWeb(parentWeb, SharedWithDetailsFieldID, "<Field\r\n                ID=\"{D3C9CAF7-044C-4C71-AE64-092981E54B33}\"\r\n                Type=\"Note\"\r\n                DisplayName=\"$Resources:core,SharedWithDetailsFieldDisplayName;\"\r\n                Name=\"SharedWithDetails\"\r\n                StaticName=\"SharedWithDetails\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />", "SharedWithDetails");
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithDetails))
			{
				flag |= EnsureFieldOnListInternal(list, siteColumn2, out sharedWithDetailsFieldInternalName);
			}
			if (list.BaseTemplate == SPListTemplateType.MySiteDocumentLibrary)
			{
				SPField siteColumn3 = EnsureFieldOnWeb(parentWeb, SharingHintHashFieldID, "<Field\r\n                ID=\"{89A0FBBC-67B4-40BD-8C9A-386B325AB4CA}\"\r\n                Type=\"Text\"\r\n                DisplayName=\"$Resources:core,SharingHintHashFieldDisplayName\"\r\n                Name=\"SharingHintHash\"\r\n                StaticName=\"SharingHintHash\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n                Hidden=\"TRUE\"\r\n            />", "SharingHintHash");
				if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharingHint))
				{
					flag |= EnsureFieldOnListInternal(list, siteColumn3, out sharingHintHashFieldInternalName);
				}
			}
			SPField siteColumn4 = EnsureFieldOnWeb(parentWeb, LastSharedByUserFieldID, "<Field\r\n                ID=\"{725E8DC4-EE43-488A-94FA-85A380AA1302}\"\r\n                Type=\"Note\"\r\n                DisplayName=\"$Resources:core,LastSharedByUserFieldDisplayName;\"\r\n                Name=\"LastSharedByUser\"\r\n                StaticName=\"LastSharedByUser\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />", "LastSharedByUser");
			SPField siteColumn5 = EnsureFieldOnWeb(parentWeb, LastSharedByTimeFieldID, "<Field\r\n                ID=\"{E954460E-4AC3-463A-A9C4-BF9E55564E24}\"\r\n                Type=\"DateTime\"\r\n                DisplayName=\"$Resources:core,LastSharedByTimeFieldDisplayName;\"\r\n                Name=\"LastSharedByTime\"\r\n                StaticName=\"LastSharedByTime\"\r\n                Group=\"_Hidden\"\r\n                Sealed=\"TRUE\"\r\n                AllowDeletion=\"FALSE\"\r\n                ReadOnly=\"TRUE\"\r\n                ShowInDisplayForm=\"FALSE\"\r\n                ShowInEditForm=\"FALSE\"\r\n                ShowInListSettings=\"FALSE\"\r\n                Viewable=\"FALSE\"\r\n            />", "LastSharedByTime");
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.IPDlpLastSharedByTesting))
			{
				flag |= EnsureFieldOnListInternal(list, siteColumn4, out lastSharedByUserFieldInternalName);
				flag |= EnsureFieldOnListInternal(list, siteColumn5, out lastSharedByTimeFieldInternalName);
			}
		}
		catch (Exception ex)
		{
			if (list != null && list.ParentWeb != null)
			{
				ULS.SendTraceTag(7094543u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "SPSharedWithHelper.EnsureSharedWithFieldOnList: Failed to add 'SharedWith', 'SharedWithDetails', 'SharingHintHash' and 'LastSharedBy*' field on list '{0}' under site '{1}'. Details: {2}", list.Title, list.ParentWeb.Url, ex);
			}
		}
		return flag;
	}

	private static SPField EnsureFieldOnWeb(SPWeb web, Guid fieldId, string fieldSchema, string fieldName)
	{
		SPField sPField = null;
		try
		{
			sPField = web.AvailableFields.GetFieldById(fieldId, bThrowException: false);
			if (sPField == null)
			{
				sPField = web.AvailableFields.GetFieldByInternalName(fieldName, bThrowException: false);
				if (sPField == null)
				{
					ULS.SendTraceTag(7094544u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.High, "SPSharedWithHelper.EnsureFieldOnWeb: Cannot find the '{0} column on site '{1}', will attempt to add it", fieldName, web.Url);
					string strName = null;
					using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ManageLists | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManageWeb))
					{
						strName = web.Fields.AddFieldAsXml(fieldSchema, addToDefaultView: false, SPAddFieldOptions.Default);
						web.Update();
						web.Invalidate();
					}
					sPField = web.Fields.GetFieldByInternalName(strName, bThrowException: true);
				}
				else if (fieldName == "SharedWithUsers" && !VerifySharedWithFieldProperties(sPField))
				{
					sPField = null;
					ULS.SendTraceTag(16786438u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "SPSharedWithHelper.EnsureFieldOnWeb: Unable to add field. Found field with internal name '{0}' on site '{1}', but it did not match the expected field type and properties.", fieldName, web.Url);
				}
				else
				{
					ULS.SendTraceTag(16786439u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Medium, "SPSharedWithHelper.EnsureFieldOnWeb: Did not find field with id '{0}' but found field with internal name '{1}' on site '{2}'", fieldId, fieldName, web.Url);
				}
			}
		}
		catch (Exception ex)
		{
			if (web != null)
			{
				ULS.SendTraceTag(7094545u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Unexpected, "SPSharedWithHelper.EnsureSharedWithFieldOnWeb: Failed to add '{0}' field as a site column on site '{1}'. Details: {2}", fieldName, web.Url, ex);
			}
		}
		return sPField;
	}

	private static bool VerifySharedWithFieldProperties(SPField sharedWithField)
	{
		if (sharedWithField.Type == SPFieldType.User && sharedWithField.TypeAsString == "UserMulti")
		{
			return sharedWithField.ReadOnlyField;
		}
		return false;
	}

	private static int IndexOfPrincipalInUserCollection(SPFieldUserValueCollection userCollection, SPPrincipal principal)
	{
		for (int i = 0; i < userCollection.Count; i++)
		{
			SPFieldUserValue sPFieldUserValue = userCollection[i];
			if (sPFieldUserValue.LookupId == principal.ID)
			{
				return i;
			}
		}
		return -1;
	}

	private static bool DoesListSupportSharedWithColumn(SPList list)
	{
		SPListTemplateType[] array = new SPListTemplateType[5]
		{
			SPListTemplateType.DocumentLibrary,
			SPListTemplateType.PictureLibrary,
			SPListTemplateType.MySiteDocumentLibrary,
			SPListTemplateType.WebPageLibrary,
			(SPListTemplateType)851
		};
		SPListTemplateType[] array2 = array;
		foreach (SPListTemplateType sPListTemplateType in array2)
		{
			if (list.BaseTemplate == sPListTemplateType)
			{
				return true;
			}
		}
		ULS.SendTraceTag(9192974u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.High, "SPSharedWithHelper.DoesListSupportSharedWithColumn: Skipping adding SharedWith column data because list is of template type: {0}.", list.BaseTemplate);
		return false;
	}
}
