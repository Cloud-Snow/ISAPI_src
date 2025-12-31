using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.Internal;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class OobProvider : DocumentIdProvider
{
	private const string SitePrefixPropId = "docid_msft_hier_siteprefix";

	private const string SitePrefixWebId = "docid_msft_hier_prefix_webid";

	private const string ListCounterPropId = "docid_msft_hier_listcnt";

	private const string ListIndexPropId = "docid_msft_hier_listidx";

	private const string ListIdPropId = "docid_msft_hier_listid";

	private const string ListIdValidatePropId = "docid_msft_hier_listid_validate";

	private const string ListSiteIdPropId = "docid_msft_hier_list_siteid";

	private const string ListGuidPropId = "docid_msft_hier_list_guid";

	internal const string ValidationRegex = "^[0-9\\p{L}]{4,12}$";

	public override bool DoCustomSearchBeforeDefaultSearch => false;

	internal static string RandomPrefix
	{
		get
		{
			RNGCryptoServiceProvider rNGCryptoServiceProvider = new RNGCryptoServiceProvider();
			byte[] array = new byte[48];
			StringBuilder stringBuilder = new StringBuilder();
			string text = "1Il0O9g8B";
			for (char c = '0'; c <= '9'; c = (char)(c + 1))
			{
				if (text.IndexOf(c.ToString(), StringComparison.OrdinalIgnoreCase) < 0)
				{
					stringBuilder.Append(c);
				}
			}
			for (char c2 = 'A'; c2 <= 'Z'; c2 = (char)(c2 + 1))
			{
				if (text.IndexOf(c2.ToString(), StringComparison.OrdinalIgnoreCase) < 0)
				{
					stringBuilder.Append(c2);
				}
			}
			rNGCryptoServiceProvider.GetBytes(array);
			StringBuilder stringBuilder2 = new StringBuilder();
			char[] array2 = stringBuilder.ToString().ToCharArray();
			for (int i = 0; i < 12; i++)
			{
				int num = LongDivHelper(ref array, (uint)stringBuilder.Length);
				stringBuilder2.Append(array2[num]);
			}
			return stringBuilder2.ToString();
		}
	}

	public override string GenerateDocumentId(SPListItem listItem)
	{
		string text = EnsureListPart(listItem);
		return text + "-" + listItem.ID.ToString(CultureInfo.InvariantCulture);
	}

	public override string GetSampleDocumentIdText(SPSite site)
	{
		return FormatSampleDocumentIdText(GetSitePrefix(site));
	}

	internal static string GetSampleDocumentIdTextFromWebProperties(Hashtable webProperties)
	{
		return FormatSampleDocumentIdText(webProperties["docid_msft_hier_siteprefix"] as string);
	}

	private static string FormatSampleDocumentIdText(string prefix)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}-1-1", new object[1] { prefix });
	}

	public override string[] GetDocumentUrlsById(SPSite site, string documentId)
	{
		try
		{
			if (!string.IsNullOrEmpty(documentId))
			{
				string[] array = documentId.Split('-');
				if (array.Length == 3)
				{
					string siteId = array[0];
					int id = int.Parse(array[1], CultureInfo.InvariantCulture);
					int id2 = int.Parse(array[2], CultureInfo.InvariantCulture);
					if (GetWebAndListId(site, siteId, id, out var webId, out var listId))
					{
						SPList sPList = LocateListByIds(site, webId, listId);
						if (sPList != null)
						{
							SPListItem itemById = sPList.GetItemById(id2);
							return new string[1] { itemById.Web.Url + '/' + itemById.Url };
						}
					}
				}
			}
		}
		catch
		{
		}
		return new string[0];
	}

	private static int LongDivHelper(ref byte[] array, uint divider)
	{
		ulong num = 0uL;
		for (int i = 0; i < array.Length; i++)
		{
			num *= 256;
			num += array[i];
			ulong num2 = num / divider;
			array[i] = (byte)num2;
			num -= divider * num2;
		}
		return (int)num;
	}

	internal static string GetSitePrefix(SPSite site)
	{
		return site.RootWeb.Properties["docid_msft_hier_siteprefix"];
	}

	internal static string GetSitePrefix(SPWeb web)
	{
		if (web.Properties.ContainsKey("docid_msft_hier_siteprefix") && (web.IsRootWeb || (web.Properties.ContainsKey("docid_msft_hier_prefix_webid") && web.Properties["docid_msft_hier_prefix_webid"] == web.ID.ToString())))
		{
			return web.Properties["docid_msft_hier_siteprefix"];
		}
		string prefix = null;
		CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool wasElevated)
		{
			prefix = GetSitePrefix(elevatedSite);
			if (string.IsNullOrEmpty(prefix))
			{
				ULS.SendTraceTag(842491238u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Document ID: site prefix not assigned to site {0}", elevatedSite.Url);
				throw new InvalidOperationException("DocID: Site prefix not set.");
			}
			elevatedWeb.Properties["docid_msft_hier_siteprefix"] = prefix;
			elevatedWeb.Properties["docid_msft_hier_prefix_webid"] = elevatedWeb.ID.ToString();
			elevatedWeb.Properties.Update();
		});
		return prefix;
	}

	public static void SetSitePrefix(SPSite site, string prefix)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (string.IsNullOrEmpty(prefix))
		{
			ULS.SendTraceTag(1647408952u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Document ID/SetSitePrefix: prefix is null/empty");
			throw new ArgumentException("Empty site prefix", "prefix");
		}
		prefix = prefix.ToUpperInvariant();
		ULS.SendTraceTag(1630694757u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/SetSitePrefix: called for site {0} with prefix '{1}'", site.Url, prefix);
		if (!IsValidSitePrefix(prefix))
		{
			ULS.SendTraceTag(1630694758u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Document ID/SetSitePrefix: prefix '{0}' is invalid", prefix);
			throw new ArgumentException("Invalid site prefix", "prefix");
		}
		site.RootWeb.Properties["docid_msft_hier_siteprefix"] = prefix;
		site.RootWeb.Properties.Update();
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessSite(site, delegate(SPWeb web)
		{
			ULS.SendTraceTag(1630694759u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/SetSitePrefix: Saving prefix on web {0}", web.Url);
			web.Properties["docid_msft_hier_siteprefix"] = prefix;
			web.Properties["docid_msft_hier_prefix_webid"] = web.ID.ToString();
			web.Properties.Update();
		}, null);
		ULS.SendTraceTag(1630694760u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/SetSitePrefix: leaving");
	}

	private static bool IsValidSitePrefix(string prefix)
	{
		if (!string.IsNullOrEmpty(prefix))
		{
			return Regex.IsMatch(prefix, "^[0-9\\p{L}]{4,12}$");
		}
		return false;
	}

	private static string EnsureSitePart(SPListItem listItem)
	{
		SPWeb web = listItem.Web;
		return GetSitePrefix(web);
	}

	private static string EnsureListPart(SPListItem listItem)
	{
		SPSite sPSite = null;
		try
		{
			ULS.SendTraceTag(964179829u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Document ID/EnsureListPart: Entering");
			SPWeb sPWeb = null;
			SPWeb sPWeb2 = null;
			string text = EnsureSitePart(listItem) + '-';
			SPFolder folder = listItem.ParentList.RootFolder;
			Guid siteId = listItem.Web.Site.ID;
			int listId = -1;
			bool flag;
			do
			{
				flag = false;
				try
				{
					bool flag2 = true;
					if (folder.Properties.ContainsKey("docid_msft_hier_list_siteid") && folder.Properties.ContainsKey("docid_msft_hier_list_guid") && folder.Properties.ContainsKey("docid_msft_hier_listid"))
					{
						if (siteId == new Guid((string)folder.Properties["docid_msft_hier_list_siteid"]) && listItem.ParentList.ID == new Guid((string)folder.Properties["docid_msft_hier_list_guid"]))
						{
							flag2 = false;
						}
						else
						{
							ULS.SendTraceTag(1664711217u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: [PRIME?] Site collection id mismatch: was {0}, now {1}", folder.Properties["docid_msft_hier_list_siteid"], siteId.ToString());
						}
					}
					if (!flag2 && folder.Properties.ContainsKey("docid_msft_hier_listid"))
					{
						listId = (int)folder.Properties["docid_msft_hier_listid"];
						if (IsValidMapping(listId, listItem))
						{
							ULS.SendTraceTag(964179832u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Document ID/EnsureListPart: Stopping iterations, root folder props contains List ID ({0})", listId);
							return text + listId.ToString(CultureInfo.InvariantCulture);
						}
					}
					CommonUtilities.RunWithElevatedSiteAndWebEx(sPSite ?? listItem.Web.Site, sPWeb ?? listItem.Web.Site.RootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedRootWeb, bool wasElevated)
					{
						ULS.SendTraceTag(964179830u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Root web='{0}'({1})", elevatedRootWeb.Url, elevatedRootWeb.ID);
						ULS.SendTraceTag(964179831u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: List='{0}'({1})", listItem.ParentList.Title, listItem.ParentList.ID);
						string text2 = elevatedRootWeb.Properties["docid_msft_hier_listidx"];
						SortedList<int, ListLocation> sortedList = null;
						if (string.IsNullOrEmpty(text2))
						{
							ULS.SendTraceTag(964179833u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Existing index empty; recreating");
							sortedList = new SortedList<int, ListLocation>();
						}
						else
						{
							ULS.SendTraceTag(964179834u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Existing index non-empty; loading");
							sortedList = (SortedList<int, ListLocation>)DictionarySerializer.Deserialize(new StringReader(text2));
							ULS.SendTraceTag(964180016u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Loaded index; size={0}", sortedList.Count);
						}
						ListLocation value = new ListLocation(listItem.Web.ID, listItem.ParentList.ID);
						int num = sortedList.IndexOfValue(value);
						if (num != -1)
						{
							ULS.SendTraceTag(964180018u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: List entry already exists at array index {0}", num);
							listId = sortedList.Keys[num];
						}
						else
						{
							string serverRelativeUrl = folder.ServerRelativeUrl;
							listId = GetUrlHash(serverRelativeUrl);
							while (sortedList.ContainsKey(listId))
							{
								ULS.SendTraceTag(8450651u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Document ID/EnsureListPart: collision found in list index {0} for list id {1}", listId, listItem.ParentList.ID);
								listId = ((listId != int.MaxValue) ? (listId + 1) : 0);
							}
							ULS.SendTraceTag(964180019u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Adding new element to index; added list id={0}", listId);
							if (sortedList.ContainsKey(listId))
							{
								sortedList[listId] = value;
							}
							else
							{
								sortedList.Add(listId, value);
							}
							StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
							DictionarySerializer.Serialize(sortedList, stringWriter);
							text2 = stringWriter.ToString();
							stringWriter.Close();
							ULS.SendTraceTag(964180020u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Updating web properties");
							elevatedRootWeb.Properties["docid_msft_hier_listcnt"] = (listId + 1).ToString(CultureInfo.InvariantCulture);
							elevatedRootWeb.Properties["docid_msft_hier_listidx"] = text2;
							elevatedRootWeb.Properties.Update();
							ULS.SendTraceTag(964180022u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Updated web properties");
						}
					});
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(964180023u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Document ID/EnsureListPart: SPException {0} ({1}, {2})", ex.ErrorCode, ex.Message, ex.StackTrace);
					if (!EventReceiverUtility.IsVersionConflictException(ex))
					{
						throw;
					}
					ULS.SendTraceTag(964180024u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Document ID/EnsureListPart: SPException is a version conflict; retrying");
					flag = true;
				}
				if (flag)
				{
					sPSite?.Close();
					sPSite = new SPSite(siteId);
					sPWeb = sPSite.RootWeb;
					SPList parentList = listItem.ParentList;
					sPWeb2 = sPSite.OpenWeb(parentList.ParentWeb.ID);
					SPList sPList = sPWeb2.Lists[parentList.ID];
					folder = sPList.RootFolder;
				}
			}
			while (flag);
			CommonUtilities.RunWithElevatedSiteAndWebEx(listItem.Web.Site, listItem.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool wasElevated)
			{
				ULS.SendTraceTag(964180025u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Updating list properties");
				SPFolder sPFolder = (wasElevated ? elevatedWeb.Lists[listItem.ParentList.ID].RootFolder : folder);
				object obj = sPFolder.Properties["docid_msft_hier_listid"];
				if (obj != null && obj is int num)
				{
					ULS.ShipAssertTag(964180065u, ULSCat.msoulscat_DLC_DM, num == listId, "Document ID/EnsureListPart: list ID inconsistent; stored={0}, trying to write={1}", num, listId);
				}
				sPFolder.Properties["docid_msft_hier_listid"] = listId;
				sPFolder.Properties["docid_msft_hier_list_siteid"] = siteId.ToString();
				sPFolder.Properties["docid_msft_hier_list_guid"] = listItem.ParentList.ID.ToString("N");
				if (sPFolder.Properties.ContainsKey("docid_msft_hier_listid_validate"))
				{
					sPFolder.Properties.Remove("docid_msft_hier_listid_validate");
				}
				sPFolder.Update();
				ULS.SendTraceTag(964180066u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/EnsureListPart: Updated list properties");
			});
			return text + listId.ToString(CultureInfo.InvariantCulture);
		}
		finally
		{
			if (sPSite != null)
			{
				sPSite.Close();
				sPSite = null;
			}
			ULS.SendTraceTag(964180067u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Document ID/EnsureListPart: Leaving");
		}
	}

	private static int GetUrlHash(string url)
	{
		using SHA256 sHA = new SHA256Managed();
		byte[] bytes = Encoding.UTF8.GetBytes(url);
		byte[] value = sHA.ComputeHash(bytes);
		int num = BitConverter.ToInt32(value, 0);
		return num & 0x7FFFFFFF;
	}

	private static bool IsValidMapping(int listId, SPListItem listItem)
	{
		bool isValidMapping = false;
		if (listItem != null)
		{
			bool flag = true;
			try
			{
				DateTime validationProp = DateTime.UtcNow.AddMinutes(1.0);
				SPFolder folder = listItem.ParentList.RootFolder;
				Hashtable properties = folder.Properties;
				if (properties.ContainsKey("docid_msft_hier_listid_validate"))
				{
					validationProp = (DateTime)properties["docid_msft_hier_listid_validate"];
					if (validationProp > DateTime.UtcNow)
					{
						ULS.SendTraceTag(8450652u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: no validation required for list {0}. Next validation time {1}", listItem.ParentList.ID, validationProp.ToString());
						return true;
					}
					validationProp = DateTime.MaxValue;
				}
				if (flag)
				{
					ULS.SendTraceTag(8450653u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: check proper list/web consistency mapping for list {0}", listItem.ParentList.ID);
					CommonUtilities.RunWithElevatedSiteAndWebEx(listItem.Web.Site, listItem.Web.Site.RootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedRootWeb, bool wasElevated)
					{
						string text = elevatedRootWeb.Properties["docid_msft_hier_listidx"];
						SortedList<int, ListLocation> sortedList = null;
						if (string.IsNullOrEmpty(text))
						{
							ULS.SendTraceTag(8450654u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Document ID/IsValidMapping: validation failed for list {0}. Web.Properties index is empty", listItem.ParentList.ID);
							isValidMapping = false;
						}
						else
						{
							ULS.SendTraceTag(8450655u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Document ID/IsValidMapping: Web.Properties index non-empty; loading");
							using (StringReader tr = new StringReader(text))
							{
								sortedList = (SortedList<int, ListLocation>)DictionarySerializer.Deserialize(tr);
							}
							ULS.SendTraceTag(8450656u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: Loaded index; size={0}", sortedList.Count);
							if (sortedList.TryGetValue(listId, out var value))
							{
								if (value.m_webGuid != listItem.Web.ID)
								{
									ULS.SendTraceTag(8450657u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Document ID/IsValidMapping: validation failed for list {0}. Web id doesn't match for list with index {1}. Web in map: {2}. Current web: {3}.", listItem.ParentList.ID, listId, value.m_webGuid, listItem.Web.ID);
									isValidMapping = false;
								}
								else if (value.m_listGuid != listItem.ParentList.ID)
								{
									ULS.SendTraceTag(8450658u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Document ID/IsValidMapping: validation failed for list {0}. List id doesn't match for list with index {1}. List in map: {2}. Current list: {3}.", listItem.ParentList.ID, listId, value.m_listGuid, listItem.ParentList.ID);
									isValidMapping = false;
								}
								else
								{
									ULS.SendTraceTag(8450688u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: validation success for list {0}, index {1}", listItem.ParentList.ID, listId);
									isValidMapping = true;
								}
							}
							else
							{
								ULS.SendTraceTag(8450659u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Document ID/IsValidMapping: validation failed for list {0}. List with id {1} not found in Web.Properties", listItem.ParentList.ID, listId);
								isValidMapping = false;
							}
						}
					});
				}
				else
				{
					isValidMapping = true;
				}
				if (isValidMapping)
				{
					CommonUtilities.RunWithElevatedSiteAndWebEx(listItem.Web.Site, listItem.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool wasElevated)
					{
						ULS.SendTraceTag(8450689u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: Updating list properties");
						SPFolder sPFolder = (wasElevated ? elevatedWeb.Lists[listItem.ParentList.ID].RootFolder : folder);
						sPFolder.Properties["docid_msft_hier_listid_validate"] = validationProp;
						sPFolder.Update();
						ULS.SendTraceTag(8450690u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: Updated list properties");
					});
				}
			}
			catch (SPException ex)
			{
				if (!EventReceiverUtility.IsVersionConflictException(ex))
				{
					ULS.SendTraceTag(8450692u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Unexpected, "Document ID/IsValidMapping: SPException {0} ({1}, {2})", ex.ErrorCode, ex.Message, ex.StackTrace);
					throw;
				}
				ULS.SendTraceTag(8450691u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Document ID/IsValidMapping: SPException is a version conflict. Will retry to update validation property on next document");
			}
		}
		return isValidMapping;
	}

	private static bool GetWebAndListId(SPSite site, string siteId, int id, out Guid webId, out Guid listId)
	{
		string strIndex = null;
		bool retValid = false;
		webId = Guid.Empty;
		listId = Guid.Empty;
		CommonUtilities.RunWithElevatedSite(site, allowUnsafeUpdates: true, delegate(SPSite newSite)
		{
			strIndex = newSite.RootWeb.Properties["docid_msft_hier_listidx"];
			if (ValidateSiteById(newSite, siteId))
			{
				retValid = true;
			}
			else
			{
				retValid = false;
			}
		});
		if (retValid)
		{
			if (string.IsNullOrEmpty(strIndex))
			{
				return false;
			}
			using StringReader tr = new StringReader(strIndex);
			SortedList<int, ListLocation> sortedList = (SortedList<int, ListLocation>)DictionarySerializer.Deserialize(tr);
			ListLocation listLocation = sortedList[id];
			listId = listLocation.m_listGuid;
			webId = listLocation.m_webGuid;
		}
		return retValid;
	}

	private static SPList LocateListByIds(SPSite site, Guid webId, Guid listId)
	{
		SPWeb sPWeb = site.OpenWeb(webId);
		if (sPWeb != null)
		{
			try
			{
				return sPWeb.Lists[listId];
			}
			catch
			{
			}
		}
		return null;
	}

	private static bool ValidateSiteById(SPSite site, string siteId)
	{
		SPPropertyBag properties = site.RootWeb.Properties;
		if (properties.ContainsKey("docid_msft_hier_siteprefix"))
		{
			return properties["docid_msft_hier_siteprefix"] == siteId;
		}
		return false;
	}
}
