using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.DirectoryServices;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal static class DirSyncWrapper
{
	internal static class DirSyncAttributeNames
	{
		internal const string LastKnownParent = "lastknownparent";

		internal const string WhenCreated = "whenCreated";

		internal const string WhenChanged = "whenChanged";

		internal const string IsDeleted = "isDeleted";

		internal const string ADSPath = "adspath";

		internal const string InstanceType = "instancetype";

		internal const string USNChanged = "uSNChanged";

		internal static string[] BookKeepingActiveDirectoryAttributes = new string[7] { "adspath", "instancetype", "isDeleted", "lastknownparent", "uSNChanged", "whenChanged", "whenCreated" };
	}

	internal const int DefaultMaximumFailuresPerDirSyncScan = 5000000;

	internal const int DefaultMaximumTermsPerLdapFilter = 100;

	internal static string ExtendedDNGuidPrefix;

	internal static int GuidStringLength;

	internal static string[] DirSyncUserAndGroupAttributes;

	static DirSyncWrapper()
	{
		ExtendedDNGuidPrefix = "<GUID=";
		GuidStringLength = Guid.Empty.ToString().Length;
		DirSyncUserAndGroupAttributes = null;
		List<string> list = new List<string>(checked(DirSyncAttributeNames.BookKeepingActiveDirectoryAttributes.Length + Microsoft.Office.Server.UserProfiles.ADImport.ProfileAttributeNames.UserAndGroupActiveDirectoryAttributes.Length));
		list.AddRange(DirSyncAttributeNames.BookKeepingActiveDirectoryAttributes);
		list.AddRange(Microsoft.Office.Server.UserProfiles.ADImport.ProfileAttributeNames.UserAndGroupActiveDirectoryAttributes);
		DirSyncUserAndGroupAttributes = list.ToArray();
	}

	internal static void RecordSourceFailure(SearchResultEntry entry, string message, Dictionary<Guid, string> itemIdSourceFailures)
	{
		if (entry == null)
		{
			throw new ArgumentNullException("entry");
		}
		if (entry.Attributes == null)
		{
			throw new ArgumentException("entry");
		}
		if (itemIdSourceFailures == null)
		{
			throw new ArgumentNullException("itemIdSourceFailures");
		}
		try
		{
			if (Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(entry, "objectGuid", out var value))
			{
				Guid key = Guid.Empty;
				if (value != null)
				{
					key = new Guid(value);
				}
				if (!itemIdSourceFailures.ContainsKey(key))
				{
					itemIdSourceFailures.Add(key, message);
				}
				return;
			}
		}
		catch (Exception)
		{
		}
		ULS.SendTraceTag(1083280u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "RecordSourceFailure: Could not record failure in processing source item '{0}' -- CANNOT try processing this item again!", entry.DistinguishedName);
	}

	internal static void CreateDirSyncRequestControlAndRequest(string rootDn, string filter, byte[] cookie, out DirSyncRequestControl dirSyncRC, out SearchRequest request)
	{
		if (rootDn == null)
		{
			using DirectoryEntry directoryEntry = new DirectoryEntry("LDAP://rootDSE");
			rootDn = directoryEntry.Properties["defaultNamingContext"].Value.ToString();
		}
		if (filter == null)
		{
			filter = "(|(objectClass=user)(objectClass=group))";
		}
		request = new SearchRequest(rootDn, filter, System.DirectoryServices.Protocols.SearchScope.Subtree, (string[])null);
		dirSyncRC = new DirSyncRequestControl(cookie, System.DirectoryServices.Protocols.DirectorySynchronizationOptions.None, int.MaxValue);
		request.Controls.Add(dirSyncRC);
		AddExtendedControls(request);
	}

	internal static void AddExtendedControls(SearchRequest request)
	{
		ShowDeletedControl control = new ShowDeletedControl();
		request.Controls.Add(control);
		ExtendedDNControl control2 = new ExtendedDNControl(ExtendedDNFlag.StandardString);
		request.Controls.Add(control2);
	}

	internal static string ObjectGuidStringFromExtendedDN(string extendedDn)
	{
		if (string.IsNullOrEmpty(extendedDn))
		{
			return string.Empty;
		}
		int num = extendedDn.IndexOf(ExtendedDNGuidPrefix, StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			throw new ADImportInvalidDataException("ObjectGuidStringFromExtendedDN: '" + ExtendedDNGuidPrefix + "' not found in extended DN '" + extendedDn + "'.");
		}
		return extendedDn.Substring(checked(num + ExtendedDNGuidPrefix.Length), GuidStringLength);
	}

	internal static string DNFromExtendedDN(string extendedDn)
	{
		if (string.IsNullOrEmpty(extendedDn))
		{
			return string.Empty;
		}
		int num = extendedDn.IndexOf("CN=", StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			num = extendedDn.IndexOf("OU=", StringComparison.OrdinalIgnoreCase);
		}
		if (num < 0)
		{
			num = extendedDn.IndexOf("DC=", StringComparison.OrdinalIgnoreCase);
		}
		if (num < 0)
		{
			throw new ADImportInvalidDataException("DNFromExtendedDN: 'CN=', 'OU=' and 'DC=' not found in extended DN '" + extendedDn + "'.");
		}
		return extendedDn.Substring(num);
	}

	internal static void ScanDirSyncChanges(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, string rootDn, string filter, Stopwatch externalTimeSpentInProfile, Stopwatch externalTimeSpentInDirectory, SPUserProfileADImportUsageEntry usage, int loopCount, ref bool fEventLogged)
	{
		string scenarioName = "UserProfileADImportJob_ScanDirSyncChanges";
		uint startTag = TaggingUtilities.ReserveTag(5792068u);
		uint successTag = TaggingUtilities.ReserveTag(5792069u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792070u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		if (ldapConnection == null || (LdapDirectoryIdentifier)ldapConnection.Directory == null || ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers == null || ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0] == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792071u), "ScanDirSyncChanges: Exception thrown: ArgumentNullException(\"ldapConnection\")");
			ULSEvent.eventOSrvADImportScanDirSyncChangesFailed.Send("ScanDirSyncChanges: Exception thrown: ArgumentNullException(\"ldapConnection\")");
			throw new ArgumentNullException("ldapConnection");
		}
		if (rootDn == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792072u), "ScanDirSyncChanges: Exception thrown: ArgumentNullException(\"rootDn\")");
			ULSEvent.eventOSrvADImportScanDirSyncChangesFailed.Send("ScanDirSyncChanges: Exception thrown: ArgumentNullException(\"rootDn\")");
			throw new ArgumentNullException("rootDn");
		}
		if (filter == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792073u), "ScanDirSyncChanges: Exception thrown: ArgumentNullException(\"filter\")");
			ULSEvent.eventOSrvADImportScanDirSyncChangesFailed.Send("ScanDirSyncChanges: Exception thrown: ArgumentNullException(\"filter\")");
			throw new ArgumentNullException("filter");
		}
		dictionary.Add("LdapServer", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0]);
		dictionary.Add("rootDn", rootDn);
		dictionary.Add("filter", filter);
		ULS.SendTraceTag(1083281u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ScanDirSyncChanges: Entering with LdapServer '{0}', rootDn '{1}', filter '{2}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, filter);
		profileConfig.SawOldData = false;
		profileConfig.IsFullSync = false;
		profileConfig.ADImportPhase = Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.Incremental;
		byte[] array = null;
		try
		{
			array = profileConfig.RetrieveCookie(ldapConnection, rootDn);
			ULS.SendTraceTag(1083282u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ScanDirSyncChanges: Retrieved stored dirSync cookie '{0}' for rootDn '{1}' on '{2}'.", profileConfig.CookieToLogString(array), rootDn, profileConfig.LdapServersToLogString(ldapConnection));
		}
		catch (Exception ex)
		{
			string text = usage.AddMessage("ScanDirSyncChanges: Could not get stored dirSync cookie for rootDn '{0}', exception '{1}': stopping DirSync scan!", rootDn, ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792074u), text, dictionary);
			ULS.SendTraceTag(1083283u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
			profileConfig.BailedOut = true;
			ULSEvent.eventOSrvADImportScanDirSyncChangesFailed.Send(text);
			return;
		}
		if (array == null)
		{
			profileConfig.RemoveAllFailures();
			profileConfig.IsFullSync = true;
			profileConfig.ADImportPhase = Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.Full;
		}
		SearchRequest request = null;
		DirSyncRequestControl dirSyncRC = null;
		externalTimeSpentInDirectory.Start();
		CreateDirSyncRequestControlAndRequest(rootDn, filter, array, out dirSyncRC, out request);
		ULS.SendTraceTag(1083284u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ScanDirSyncChanges: Created DirSync Request Control and Request with LdapServer '{0}', rootDn '{1}', filter '{2}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, filter);
		List<string> list = new List<string>(DirSyncUserAndGroupAttributes);
		if (profileConfig.mapping != null && profileConfig.mapping.PropertyMapping != null)
		{
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping item in profileConfig.mapping.PropertyMapping)
			{
				if (!list.Contains(item.ADAttribute))
				{
					list.Add(item.ADAttribute);
				}
			}
		}
		string[] value = list.ToArray();
		request.Attributes.AddRange(value);
		externalTimeSpentInDirectory.Stop();
		try
		{
			ProcessChanges(profileConfig, ldapConnection, adMapping, rootDn, externalTimeSpentInProfile, externalTimeSpentInDirectory, usage, loopCount, ref fEventLogged, request, dirSyncRC, null);
			dictionary.Add("ImportSuccessCount", usage.ImportSuccessCount);
			dictionary.Add("ImportFailureCount", usage.ImportFailureCount);
			sPReliabilityMonitor.Success(dictionary);
		}
		catch (Exception ex2)
		{
			string text2 = "ScanDirSyncChanges: ProcessChanges failed with exception " + ex2.ToString();
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6132954u), text2, dictionary);
			ULSEvent.eventOSrvADImportScanDirSyncChangesFailed.Send(text2);
			throw;
		}
		finally
		{
			ULS.SendTraceTag(1083329u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: Leaving with LdapServer '{0}', rootDn '{1}', filter '{2}', totalSuccesses '{3}', totalFailures '{4}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, filter, usage.ImportSuccessCount, usage.ImportFailureCount);
		}
	}

	private static void ProcessChanges(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, string rootDn, Stopwatch externalTimeSpentInProfile, Stopwatch externalTimeSpentInDirectory, SPUserProfileADImportUsageEntry usage, int loopCount, ref bool fEventLogged, SearchRequest request, DirectoryControl pagingControl, List<MinimalItemInfo> itemsLeft)
	{
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		bool flag = true;
		bool flag2 = false;
		int num = 0;
		int num2 = 0;
		int num3 = 0;
		DirSyncRequestControl dirSyncRequestControl = pagingControl as DirSyncRequestControl;
		bool flag3 = dirSyncRequestControl != null;
		PageResultRequestControl pageResultRequestControl = (flag3 ? null : (pagingControl as PageResultRequestControl));
		Type type = (flag3 ? typeof(DirSyncResponseControl) : typeof(PageResultResponseControl));
		byte[] array = null;
		checked
		{
			try
			{
				while (flag)
				{
					List<Guid> itemIdSuccesses = new List<Guid>();
					Dictionary<Guid, string> itemIdFailures = new Dictionary<Guid, string>();
					List<Guid> list = new List<Guid>();
					SearchResponse searchResponse = null;
					string text = null;
					bool flag4 = false;
					bool flag5 = false;
					try
					{
						externalTimeSpentInDirectory.Start();
						try
						{
							searchResponse = (SearchResponse)ldapConnection.SendRequest(request);
						}
						catch (LdapException ex)
						{
							if (ex.ErrorCode == 49)
							{
								ULSEvent.eventOSrvADImportInvalidCredentials_sss.Send(adMapping.DcName, adMapping.RootDn, adMapping.UserName);
								fEventLogged = true;
							}
							throw;
						}
						catch
						{
							throw;
						}
						finally
						{
							externalTimeSpentInDirectory.Stop();
						}
						num++;
						if (searchResponse == null)
						{
							text = usage.AddMessage("ScanDirSyncChanges: Dirsync request returned null response: page {0}, LdapServer '{1}', rootDn '{2}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
							ULS.SendTraceTag(1083285u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
							flag4 = true;
						}
						else if (searchResponse.Entries == null)
						{
							text = usage.AddMessage("ScanDirSyncChanges: Dirsync request returned null Entries: page {0}, LdapServer '{1}', rootDn '{2}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
							ULS.SendTraceTag(1083286u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
							flag4 = true;
						}
						else if (searchResponse.Controls == null)
						{
							text = usage.AddMessage("ScanDirSyncChanges: Dirsync request returned null Controls: page {0}, LdapServer '{1}', rootDn '{2}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
							ULS.SendTraceTag(1083287u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
							flag4 = true;
						}
						else if (searchResponse.ResultCode != ResultCode.Success)
						{
							text = usage.AddMessage("ScanDirSyncChanges: Dirsync request returned error code: page {0}, LdapServer '{1}', rootDn '{2}', result '{3}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, searchResponse.ResultCode.ToString());
							ULS.SendTraceTag(1083288u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
							flag4 = true;
						}
					}
					catch (Exception ex2)
					{
						text = usage.AddMessage("ScanDirSyncChanges: Exception thrown by Dirsync request: page {0}, LdapServer '{1}', rootDn '{2}', exception '{3}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, ex2.ToString());
						ULS.SendTraceTag(1083290u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
						flag4 = true;
					}
					if (flag4)
					{
						flag2 = true;
						if (!string.IsNullOrEmpty(text))
						{
							ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text);
						}
					}
					try
					{
						if (!flag2 && searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
						{
							ULS.SendTraceTag(1083291u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: Got searchResponse with '{0}' entries, on page '{1}'", searchResponse.Entries.Count.ToString(CultureInfo.InvariantCulture), num.ToString(CultureInfo.InvariantCulture));
							foreach (SearchResultEntry entry in searchResponse.Entries)
							{
								num2++;
								List<Guid> itemIdSuccesses2 = null;
								Dictionary<Guid, string> itemIdFailures2 = null;
								List<Guid> itemIdOUFiltered = null;
								ULS.SendTraceTag(1083292u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: SearchResponse Entry #{0}, DistinguishedName '{1}'.", searchResponse.Entries.IndexOf(entry), entry.DistinguishedName);
								try
								{
									int countAdds = 0;
									int countDeletes = 0;
									int countUpdates = 0;
									if (itemsLeft != null)
									{
										try
										{
											MinimalItemInfo item = new MinimalItemInfo(entry);
											itemsLeft.Add(item);
										}
										catch (Exception ex3)
										{
											ULS.SendTraceTag(3973522u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProbeAheadDirSyncChanges: Exception creating minimal item info for entry {0}: Exception {1}. This will be ignored in the probe ahead.", entry.DistinguishedName, ex3.ToString());
										}
										continue;
									}
									if (!Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.QueueSearchResultEntry(profileConfig, ldapConnection, rootDn, entry, out itemIdSuccesses2, out itemIdFailures2, out itemIdOUFiltered, externalTimeSpentInProfile, loopCount, out countAdds, out countDeletes, out countUpdates))
									{
										usage.ImportIgnoredCount++;
									}
									usage.ExportAdds += countAdds;
									usage.ExportDeletes += countDeletes;
									usage.ExportUpdates += countUpdates;
									if (itemIdSuccesses2 != null)
									{
										foreach (Guid item2 in itemIdSuccesses2)
										{
											itemIdSuccesses.Add(item2);
										}
									}
									if (itemIdFailures2 != null)
									{
										foreach (KeyValuePair<Guid, string> item3 in itemIdFailures2)
										{
											itemIdFailures.Add(item3.Key, item3.Value);
										}
									}
									if (itemIdOUFiltered == null)
									{
										continue;
									}
									foreach (Guid item4 in itemIdOUFiltered)
									{
										list.Add(item4);
									}
								}
								catch (ADImportInvalidDataException ex4)
								{
									RecordSourceFailure(entry, ex4.ToString(), dictionary);
								}
								catch (ADImportNotSupportedException ex5)
								{
									RecordSourceFailure(entry, ex5.ToString(), dictionary);
								}
								catch (ADImportOverflowException ex6)
								{
									RecordSourceFailure(entry, ex6.ToString(), dictionary);
								}
							}
							ULS.SendTraceTag(1083293u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: Processed searchResponse with '{0}' successes, '{1}' failures, '{2}' OU filtered on page '{3}'", itemIdSuccesses.Count.ToString(CultureInfo.InvariantCulture), itemIdFailures.Count.ToString(CultureInfo.InvariantCulture), list.Count.ToString(CultureInfo.InvariantCulture), num.ToString(CultureInfo.InvariantCulture));
						}
					}
					catch (Exception ex7)
					{
						text = usage.AddMessage("ScanDirSyncChanges: Batch-abort Exception in processing response for page '{0}', exception '{1}': assuming all successes if any are failures, and stopping further dirSync requests for this batch!", num.ToString(CultureInfo.InvariantCulture), ex7.ToString());
						ULS.SendTraceTag(1083294u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
						ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text);
						if (itemsLeft == null)
						{
							flag5 = true;
							if (itemIdSuccesses != null && itemIdSuccesses.Count > 0)
							{
								if (itemIdFailures != null)
								{
									foreach (Guid item5 in itemIdSuccesses)
									{
										itemIdFailures.Add(item5, text);
									}
								}
								itemIdSuccesses.Clear();
							}
							if (searchResponse != null && searchResponse.Entries != null)
							{
								foreach (SearchResultEntry entry2 in searchResponse.Entries)
								{
									Guid key = new Guid(ObjectGuidStringFromExtendedDN(entry2.DistinguishedName));
									if (!itemIdFailures.ContainsKey(key))
									{
										itemIdFailures.Add(key, text);
									}
									ULS.SendTraceTag(2127182u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "   ScanDirSyncChanges: Critical failure to process entry with objectGuid='{0}', DN='{1}': must ForceImportItem.", ObjectGuidStringFromExtendedDN(entry2.DistinguishedName), DNFromExtendedDN(entry2.DistinguishedName));
								}
							}
						}
					}
					if (itemsLeft == null)
					{
						if (itemIdSuccesses != null && itemIdSuccesses.Count > 0)
						{
							usage.ImportSuccessCount += itemIdSuccesses.Count;
							itemIdSuccesses.Clear();
						}
						if (list != null && list.Count > 0)
						{
							profileConfig.SaveFailures(rootDn, fOUFiltered: true, list);
						}
						if (itemIdFailures != null && itemIdFailures.Count > 0)
						{
							if (flag5)
							{
								profileConfig.SaveFailures(rootDn, fOUFiltered: false, itemIdFailures);
							}
							usage.ImportFailureCount += itemIdFailures.Count;
							if (usage.ImportFailureCount > profileConfig.MaximumFailuresPerDirSyncScan)
							{
								text = usage.AddMessage("ScanDirSyncChanges: Total failures '{0}' exceeded maximum of '{1}' per dirSync scan! Stopping further dirSync requests after '{2}' pages...", usage.ImportFailureCount, profileConfig.MaximumFailuresPerDirSyncScan, num);
								ULS.SendTraceTag(1083295u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, text);
								ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text);
								flag2 = true;
								profileConfig.SaveFailures(rootDn, fOUFiltered: false, itemIdFailures);
							}
							itemIdFailures.Clear();
						}
					}
					if (!flag4)
					{
						bool flag6 = false;
						DirectoryControl directoryControl = null;
						DirectoryControl[] controls = searchResponse.Controls;
						foreach (DirectoryControl directoryControl2 in controls)
						{
							if (directoryControl2.GetType() == type)
							{
								flag6 = true;
								directoryControl = directoryControl2;
								break;
							}
						}
						if (!flag6)
						{
							text = usage.AddMessage("ScanDirSyncChanges: Dirsync response did not contain DirectoryControl: page {0}, LdapServer '{1}', rootDn '{2}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
							ULS.SendTraceTag(1083296u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
						}
						if (flag3)
						{
							DirSyncResponseControl dirSyncResponseControl = directoryControl as DirSyncResponseControl;
							array = dirSyncResponseControl.Cookie;
							flag = dirSyncResponseControl.MoreData;
							dirSyncRequestControl.Cookie = array;
						}
						else
						{
							array = ((PageResultResponseControl)directoryControl).Cookie;
							flag = array.Length != 0;
							pageResultRequestControl.Cookie = array;
						}
						ULS.SendTraceTag(1083297u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: Done with searchResponse, bMoreData is '{0}' on page '{1}'", flag.ToString(), num.ToString(CultureInfo.InvariantCulture));
					}
					if (itemsLeft != null)
					{
						if (flag2)
						{
							ULS.SendTraceTag(3973523u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProbeAheadDirSyncChanges: bBailOut is TRUE set profileConfig Bailout and break");
							break;
						}
						continue;
					}
					bool flag7 = flag2 || !flag;
					ULS.SendTraceTag(1083299u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: Taking Checkpoint, bFinalCall '{0}'.", flag7);
					try
					{
						int countAdds2 = 0;
						int countDeletes2 = 0;
						int countUpdates2 = 0;
						Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.Flush(profileConfig, ldapConnection, adMapping, bFinalCall: true, flag7, out itemIdSuccesses, out itemIdFailures, externalTimeSpentInProfile, out countAdds2, out countDeletes2, out countUpdates2);
						usage.ExportAdds += countAdds2;
						usage.ExportDeletes += countDeletes2;
						usage.ExportUpdates += countUpdates2;
					}
					catch (ADImportBatchAbortException ex8)
					{
						text = usage.AddMessage("ScanDirSyncChanges: Batch-abort Exception in Flush for page '{0}', exception '{1}': assuming all successes if any are failures, and stopping further dirSync requests for this batch!", num.ToString(CultureInfo.InvariantCulture), ex8.ToString());
						ULS.SendTraceTag(2134802u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
						ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text);
						if (itemIdSuccesses != null && itemIdFailures != null)
						{
							foreach (Guid item6 in itemIdSuccesses)
							{
								itemIdFailures.Add(item6, string.Empty);
							}
							itemIdSuccesses.Clear();
						}
						if (itemIdFailures != null)
						{
							usage.ImportFailureCount += itemIdFailures.Count;
							foreach (KeyValuePair<Guid, string> item7 in itemIdFailures)
							{
								dictionary.Add(item7.Key, item7.Value);
							}
							itemIdFailures.Clear();
						}
					}
					if (itemIdSuccesses != null && itemIdSuccesses.Count > 0)
					{
						usage.ImportSuccessCount += itemIdSuccesses.Count;
						itemIdSuccesses.Clear();
					}
					if (itemIdFailures != null && itemIdFailures.Count > 0)
					{
						usage.ImportFailureCount += itemIdFailures.Count;
						itemIdFailures.Clear();
					}
					if (dictionary != null && dictionary.Count > 0)
					{
						profileConfig.SaveFailures(rootDn, fOUFiltered: false, dictionary);
						usage.ImportFailureCount += dictionary.Count;
						dictionary.Clear();
					}
					if (flag3 && ldapConnection != null && rootDn != null && array != null)
					{
						profileConfig.SaveCookie(ldapConnection, rootDn, array, flag);
						num3++;
					}
					if (flag2)
					{
						ULS.SendTraceTag(1627617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ScanDirSyncChanges: bBailOut is TRUE set profileConfig Bailout and break");
						profileConfig.BailedOut = true;
						break;
					}
				}
			}
			catch (Exception ex9)
			{
				string text2 = usage.AddMessage("ScanDirSyncChanges: Exception in dirSync scan loop '{0}': terminating further scan!", ex9.ToString());
				ULS.SendTraceTag(1083328u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, text2);
				ULSEvent.eventOSrvADImportProcessChangesFailed.Send(text2);
			}
		}
	}

	internal static void RunFullImport(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU, string filter, Stopwatch externalTimeSpentInProfile, Stopwatch externalTimeSpentInDirectory, SPUserProfileADImportUsageEntry usage, ref bool fEventLogged)
	{
		string scenarioName = "UserProfileADImportJob_RunFullImport";
		uint startTag = TaggingUtilities.ReserveTag(5792075u);
		uint successTag = TaggingUtilities.ReserveTag(5792076u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792077u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("OU", importOU.OU);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			ULS.SendTraceTag(3465244u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RunFullImport: Starting a full import for OU '{0}'", importOU.OU);
			List<string> list = new List<string>(DirSyncUserAndGroupAttributes);
			if (importOU.FilterOutUnlicensed)
			{
				RunFullImportForEdu(profileConfig, importOU, sPReliabilityMonitor);
				filter = "(objectClass=group)";
			}
			else if (profileConfig.mapping != null && profileConfig.mapping.PropertyMapping != null)
			{
				foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping item in profileConfig.mapping.PropertyMapping)
				{
					if (!list.Contains(item.ADAttribute))
					{
						list.Add(item.ADAttribute);
					}
				}
			}
			string rootDn = profileConfig.mapping.RootDn;
			string text = importOU.OU;
			if (!text.EndsWith(rootDn, StringComparison.OrdinalIgnoreCase))
			{
				externalTimeSpentInDirectory.Start();
				try
				{
					ULS.SendTraceTag(3465247u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RunFullImport: Finding the full path for OU '{0}'", importOU.OU);
					text = FindOUPath(ldapConnection, rootDn, text);
					if (string.IsNullOrEmpty(text))
					{
						string text2 = "RunFullImport: The OU '" + importOU.OU + "' does not exist in '" + rootDn + "'; exiting.";
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792079u), text2, dictionary);
						ULS.SendTraceTag(3465248u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text2);
						return;
					}
					ULS.SendTraceTag(3465249u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RunFullImport: The full path for OU '{0}' is '{1}'.", importOU.OU, text);
				}
				catch (Exception ex)
				{
					string text3 = string.Concat("RunFullImport: Failed to find the full path for OU '", importOU.OU, "': '", ex, "'.");
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792080u), text3, dictionary);
					ULS.SendTraceTag(3465250u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text3);
					throw;
				}
				finally
				{
					externalTimeSpentInDirectory.Stop();
				}
			}
			SearchRequest searchRequest = new SearchRequest(text, filter, System.DirectoryServices.Protocols.SearchScope.Subtree, list.ToArray());
			ExtendedDNControl control = new ExtendedDNControl(ExtendedDNFlag.StandardString);
			searchRequest.Controls.Add(control);
			PageResultRequestControl pageResultRequestControl = new PageResultRequestControl(1000);
			searchRequest.Controls.Add(pageResultRequestControl);
			ULS.SendTraceTag(3465251u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RunFullImport: Created Paged Request Control and Request with LdapServer '{0}', rootOU '{1}', filter '{2}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], text, filter);
			profileConfig.SawOldData = false;
			profileConfig.IsFullSync = true;
			profileConfig.ADImportPhase = Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.Full;
			long importSuccessCount = usage.ImportSuccessCount;
			long importFailureCount = usage.ImportFailureCount;
			try
			{
				ProcessChanges(profileConfig, ldapConnection, profileConfig.mapping, profileConfig.mapping.RootDn, externalTimeSpentInProfile, externalTimeSpentInDirectory, usage, 1, ref fEventLogged, searchRequest, pageResultRequestControl, null);
			}
			catch (Exception ex2)
			{
				string text4 = "RunFullImport: Failed full import for OU '" + importOU.OU + "': '" + ex2.ToString() + "'";
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792081u), text4, dictionary);
				ULS.SendTraceTag(3465280u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text4);
				throw;
			}
			dictionary.Add("totalSuccesses", usage.ImportSuccessCount - importSuccessCount);
			dictionary.Add("totalFailures", usage.ImportFailureCount - importFailureCount);
			sPReliabilityMonitor.Success(dictionary);
			ULS.SendTraceTag(3465281u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RunFullImport: full import for OU '{0}', totalSuccesses '{1}', totalFailures '{2}'", importOU.OU, usage.ImportSuccessCount - importSuccessCount, usage.ImportFailureCount - importFailureCount);
		}
	}

	private static void RunFullImportForEdu(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU, SPReliabilityMonitor monitor)
	{
		ULS.SendTraceTag(3465245u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "RunFullImport: OU '{0}' is an EDU tenant. Setting all existing users for retry", importOU.OU);
		if (!profileConfig.upa.TryGetPartitionIDFromSynchronizationOU(importOU.OU, out var partitionId))
		{
			throw new TenantOUNotFoundException(importOU.OU);
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("OU", importOU.OU);
		dictionary.Add("partitionId", partitionId);
		string dbSchema;
		bool isDefaultSchema;
		SqlSession profileDatabaseSqlSession = profileConfig.upa.GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
		if (isDefaultSchema)
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_ADImportSetUsersForRetry");
				sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = profileConfig.mapping.DcId;
				sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = importOU.OU;
				try
				{
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
					return;
				}
				catch (SqlException ex)
				{
					string text = "RunFullImport: Error calling profile_ADImportSetUsersForRetry for OU '" + importOU.OU + "': " + ex.ToString() + ".";
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792078u), text, dictionary);
					ULS.SendTraceTag(3465246u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
					throw;
				}
			}
		}
		long num = 0L;
		while (true)
		{
			Dictionary<Guid, string> dictionary2 = new Dictionary<Guid, string>();
			using (SqlCommand sqlCommand2 = new SqlCommand())
			{
				sqlCommand2.CommandType = CommandType.StoredProcedure;
				sqlCommand2.SetCommandText(dbSchema, "profile_ADImportSetUsersForRetry");
				sqlCommand2.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier).Value = partitionId;
				sqlCommand2.Parameters.Add("@FirstId", SqlDbType.BigInt).Value = num;
				try
				{
					using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand2);
					while (sqlDataReader.Read())
					{
						dictionary2[(Guid)sqlDataReader["ItemId"]] = (string)sqlDataReader["ErrorMessage"];
						num = (long)sqlDataReader["RecordId"];
					}
				}
				catch (SqlException ex2)
				{
					string text2 = "RunFullImport: Error calling profile_ADImportSetUsersForRetry for OU '" + importOU.OU + "': " + ex2.ToString() + ".";
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5845588u), text2, dictionary);
					ULS.SendTraceTag(5845589u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text2);
					throw;
				}
			}
			if (dictionary2.Count == 0)
			{
				break;
			}
			Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportFailedItems.Add(profileConfig.upa, profileConfig.mapping.DcId, fOUFiltered: false, dictionary2, isMultiTenant: false);
		}
	}

	internal static string FindOUPath(LdapConnection ldapConnection, string rootDn, string ou)
	{
		string ldapFilter = string.Format(CultureInfo.InvariantCulture, "(&(objectClass=OrganizationalUnit)(name={0}))", new object[1] { ou });
		SearchRequest searchRequest = new SearchRequest(rootDn, ldapFilter, System.DirectoryServices.Protocols.SearchScope.Subtree, (string[])null);
		searchRequest.SizeLimit = 1;
		SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
		if (!string.IsNullOrEmpty(searchResponse.ErrorMessage))
		{
			throw new ADImportInvalidDataException(searchResponse.ErrorMessage);
		}
		if (searchResponse.Entries == null || searchResponse.Entries.Count == 0)
		{
			return null;
		}
		return searchResponse.Entries[0].DistinguishedName;
	}

	internal static string BuildLdapFilterOctetString(byte[] bytes)
	{
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < bytes.Length; i = checked(i + 1))
		{
			stringBuilder.AppendFormat("\\{0}", bytes[i].ToString("X2"));
		}
		return stringBuilder.ToString();
	}

	internal static bool ScanItemChanges(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, string rootDn, List<Guid> itemIds, Stopwatch externalTimeSpentInProfile, Stopwatch externalTimeSpentInDirectory, out long totalSuccesses, out long totalFailures, out long totalIgnored, out Dictionary<Guid, string> itemIdFailuresRemaining, out string redirectDC, SPUserProfileADImportUsageEntry usage, int loopCount)
	{
		string scenarioName = "UserProfileADImportJob_ScanItemChanges";
		uint startTag = TaggingUtilities.ReserveTag(5792082u);
		uint successTag = TaggingUtilities.ReserveTag(5792083u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792084u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("LDAPServer", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0]);
		dictionary.Add("RootDN", rootDn);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			totalSuccesses = 0L;
			totalFailures = 0L;
			totalIgnored = 0L;
			if (itemIds == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792085u), "ScanItemChanges: Exception thrown: ArgumentNullException(\"itemIds\")", dictionary);
				throw new ArgumentNullException("itemIds");
			}
			bool flag = false;
			int num = 0;
			int i = 0;
			itemIdFailuresRemaining = new Dictionary<Guid, string>();
			Dictionary<Guid, string> dictionary2 = new Dictionary<Guid, string>();
			redirectDC = null;
			profileConfig.IsFullSync = true;
			profileConfig.SawOldData = false;
			while (i < itemIds.Count)
			{
				List<Guid> itemIdSuccesses = new List<Guid>();
				Dictionary<Guid, string> itemIdFailures = new Dictionary<Guid, string>();
				bool flag2 = false;
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("(| ");
				for (i = num * profileConfig.MaximumTermsPerLdapFilter; i < (num + 1) * profileConfig.MaximumTermsPerLdapFilter && i < itemIds.Count; i++)
				{
					byte[] bytes = itemIds[i].ToByteArray();
					string text = BuildLdapFilterOctetString(bytes);
					string value = string.Format(CultureInfo.InvariantCulture, "({0}={1})", new object[2] { "objectGuid", text });
					stringBuilder.Append(value);
				}
				stringBuilder.Append(")");
				SearchResponse searchResponse = null;
				try
				{
					externalTimeSpentInDirectory.Start();
					SearchRequest searchRequest = new SearchRequest(rootDn, stringBuilder.ToString(), System.DirectoryServices.Protocols.SearchScope.Subtree, (string[])null);
					AddExtendedControls(searchRequest);
					List<string> list = new List<string>(DirSyncUserAndGroupAttributes);
					if (profileConfig.mapping != null && profileConfig.mapping.PropertyMapping != null)
					{
						foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping item in profileConfig.mapping.PropertyMapping)
						{
							if (!list.Contains(item.ADAttribute))
							{
								list.Add(item.ADAttribute);
							}
						}
					}
					string[] value2 = list.ToArray();
					searchRequest.Attributes.AddRange(value2);
					searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
					externalTimeSpentInDirectory.Stop();
					if (searchResponse == null)
					{
						string text2 = usage.AddMessage("ScanItemChanges: Search request returned null response: page {0}, LdapServer '{1}', rootDn '{2}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792086u), text2 + "Exception thrown: ADImportInvalidDataException", dictionary);
						ULS.SendTraceTag(1083330u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text2);
						throw new ADImportInvalidDataException("ScanItemChanges: SendRequest returned null response");
					}
					if (searchResponse.ResultCode == ResultCode.Referral && searchResponse.Referral.Length >= 1)
					{
						redirectDC = searchResponse.Referral[0].Host;
						sPReliabilityMonitor.Success(dictionary);
						return false;
					}
					if (searchResponse.ResultCode != ResultCode.Success)
					{
						string text3 = usage.AddMessage("ScanItemChanges: Search request returned error code: page {0}, LdapServer '{1}', rootDn '{2}', result '{3}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, searchResponse.ResultCode.ToString());
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792087u), text3 + ". Exception thrown: ADImportInvalidDataException and error message was: " + searchResponse.ErrorMessage, dictionary);
						ULS.SendTraceTag(1083331u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text3);
						throw new ADImportInvalidDataException("ScanItemChanges: SendRequest returned failure code.  ResultCode: " + searchResponse.ResultCode.ToString() + ", ErrorMessage: " + searchResponse.ErrorMessage);
					}
				}
				catch (Exception ex)
				{
					string text4 = usage.AddMessage("ScanItemChanges: Exception thrown by LDAP Error Item request: page {0}, LdapServer '{1}', rootDn '{2}', exception '{3}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, ex.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792088u), text4, dictionary);
					ULS.SendTraceTag(1454176u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text4);
					flag = true;
					ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text4);
				}
				try
				{
					num++;
					if (!flag && searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
					{
						ULS.SendTraceTag(1083333u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanItemChanges: Got searchResponse with '{0}' entries.", searchResponse.Entries.Count.ToString(CultureInfo.InvariantCulture));
						foreach (SearchResultEntry entry in searchResponse.Entries)
						{
							List<Guid> itemIdSuccesses2 = null;
							Dictionary<Guid, string> itemIdFailures2 = null;
							List<Guid> itemIdOUFiltered = null;
							ULS.SendTraceTag(1083334u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanDirSyncChanges: SearchResponse Entry #{0}, DistinguishedName '{1}'.", searchResponse.Entries.IndexOf(entry), entry.DistinguishedName);
							try
							{
								int countAdds = 0;
								int countDeletes = 0;
								int countUpdates = 0;
								if (!Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.QueueSearchResultEntry(profileConfig, ldapConnection, rootDn, entry, out itemIdSuccesses2, out itemIdFailures2, out itemIdOUFiltered, externalTimeSpentInProfile, loopCount, out countAdds, out countDeletes, out countUpdates))
								{
									totalIgnored++;
								}
								usage.ExportAdds += countAdds;
								usage.ExportDeletes += countDeletes;
								usage.ExportUpdates += countUpdates;
								if (itemIdSuccesses2 != null)
								{
									itemIdSuccesses.AddRange(itemIdSuccesses2);
								}
								if (itemIdFailures2 == null)
								{
									continue;
								}
								foreach (KeyValuePair<Guid, string> item2 in itemIdFailures2)
								{
									itemIdFailures.Add(item2.Key, item2.Value);
								}
							}
							catch (ADImportInvalidDataException ex2)
							{
								sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792089u), "ScanItemChanges:  Exception thrown: " + ex2.ToString(), dictionary);
								RecordSourceFailure(entry, ex2.ToString(), dictionary2);
							}
							catch (ADImportNotSupportedException ex3)
							{
								sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792090u), "ScanItemChanges: Exception thrown: " + ex3.ToString(), dictionary);
								RecordSourceFailure(entry, ex3.ToString(), dictionary2);
							}
							catch (ADImportOverflowException ex4)
							{
								sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792091u), "ScanItemChanges:  Exception thrown: " + ex4.ToString(), dictionary);
								RecordSourceFailure(entry, ex4.ToString(), dictionary2);
							}
						}
						ULS.SendTraceTag(1083335u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScanItemChanges: Processed searchResponse with '{0}' successes, '{1}' failures.", itemIdSuccesses.Count.ToString(CultureInfo.InvariantCulture), itemIdFailures.Count.ToString(CultureInfo.InvariantCulture));
					}
				}
				catch (Exception ex5)
				{
					string text5 = usage.AddMessage("ScanItemChanges: Batch-abort Exception in processing response: exception '{0}': assuming all successes if any are failures, and stopping further item change requests for this batch!", ex5.ToString());
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792092u), "ScanItemChanges: " + text5, dictionary);
					ULS.SendTraceTag(1083336u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, text5);
					ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text5);
					flag2 = true;
					if (itemIdSuccesses != null && itemIdSuccesses.Count > 0)
					{
						if (itemIdFailures != null)
						{
							foreach (Guid item3 in itemIdSuccesses)
							{
								itemIdFailures.Add(item3, text5);
							}
						}
						itemIdSuccesses.Clear();
					}
					if (searchResponse != null && searchResponse.Entries != null)
					{
						foreach (SearchResultEntry entry2 in searchResponse.Entries)
						{
							Guid key = new Guid(ObjectGuidStringFromExtendedDN(entry2.DistinguishedName));
							if (!itemIdFailures.ContainsKey(key))
							{
								itemIdFailures.Add(key, text5);
							}
							ULS.SendTraceTag(2127183u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "   ScanItemChanges: Critical failure to process entry with objectGuid='{0}', DN='{1}': must ForceImportItem.", ObjectGuidStringFromExtendedDN(entry2.DistinguishedName), DNFromExtendedDN(entry2.DistinguishedName));
						}
					}
				}
				if (itemIdSuccesses != null && itemIdSuccesses.Count > 0)
				{
					totalSuccesses += itemIdSuccesses.Count;
					itemIdSuccesses.Clear();
				}
				if (itemIdFailures != null && itemIdFailures.Count > 0)
				{
					if (flag2)
					{
						profileConfig.SaveFailures(rootDn, fOUFiltered: false, itemIdFailures);
					}
					foreach (KeyValuePair<Guid, string> item4 in itemIdFailures)
					{
						itemIdFailuresRemaining.Add(item4.Key, item4.Value);
					}
					totalFailures += itemIdFailures.Count;
					if (totalFailures > profileConfig.MaximumFailuresPerDirSyncScan)
					{
						string text6 = usage.AddMessage("ScanItemChanges: Total failures '{0}' exceeded maximum of '{1}' per item scan! Stopping further requests after '{2}' pages...", totalFailures, profileConfig.MaximumFailuresPerDirSyncScan, num);
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792093u), text6, dictionary);
						ULS.SendTraceTag(1083337u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, text6);
						ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text6);
						flag = true;
					}
					itemIdFailures.Clear();
				}
				if (profileConfig.ShouldStop)
				{
					flag = true;
				}
				if (i >= itemIds.Count || flag)
				{
					try
					{
						int countAdds2 = 0;
						int countDeletes2 = 0;
						int countUpdates2 = 0;
						Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.Flush(profileConfig, ldapConnection, adMapping, bFinalCall: false, !flag, out itemIdSuccesses, out itemIdFailures, externalTimeSpentInProfile, out countAdds2, out countDeletes2, out countUpdates2);
						usage.ExportAdds += countAdds2;
						usage.ExportDeletes += countDeletes2;
						usage.ExportUpdates += countUpdates2;
					}
					catch (ADImportBatchAbortException ex6)
					{
						string text7 = usage.AddMessage("ScanItemChanges: Batch-abort Exception in Flush for page '{0}', exception '{1}': assuming all successes if any are failures, and stopping further item change requests for this batch!", num.ToString(CultureInfo.InvariantCulture), ex6.ToString());
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792094u), text7, dictionary);
						ULS.SendTraceTag(2134803u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text7);
						ULSEvent.eventOSrvADImportDirSyncFailed_s.Send(text7);
						if (itemIdSuccesses != null && itemIdFailures != null)
						{
							foreach (Guid item5 in itemIdSuccesses)
							{
								itemIdFailures.Add(item5, string.Empty);
							}
							itemIdSuccesses.Clear();
						}
						if (itemIdFailures != null)
						{
							totalFailures += itemIdFailures.Count;
							foreach (KeyValuePair<Guid, string> item6 in itemIdFailures)
							{
								dictionary2.Add(item6.Key, item6.Value);
							}
							itemIdFailures.Clear();
						}
					}
					if (itemIdSuccesses != null && itemIdSuccesses.Count > 0)
					{
						totalSuccesses += itemIdSuccesses.Count;
						itemIdSuccesses.Clear();
					}
					if (itemIdFailures != null && itemIdFailures.Count > 0)
					{
						foreach (KeyValuePair<Guid, string> item7 in itemIdFailures)
						{
							itemIdFailuresRemaining.Add(item7.Key, item7.Value);
						}
						totalFailures += itemIdFailures.Count;
						itemIdFailures.Clear();
					}
				}
				if (flag)
				{
					profileConfig.BailedOut = true;
					break;
				}
			}
			if (dictionary2 != null && dictionary2.Count > 0)
			{
				profileConfig.SaveFailures(rootDn, fOUFiltered: false, dictionary2);
				foreach (KeyValuePair<Guid, string> item8 in dictionary2)
				{
					itemIdFailuresRemaining.Add(item8.Key, item8.Value);
				}
				totalFailures += dictionary2.Count;
				dictionary2.Clear();
			}
			for (; i < itemIds.Count; i++)
			{
				itemIdFailuresRemaining.Add(itemIds[i], string.Empty);
			}
			dictionary.Add("TotalSuccesses", totalSuccesses);
			dictionary.Add("TotalFailures", totalFailures);
			dictionary.Add("ExportAdds", usage.ExportAdds);
			dictionary.Add("ExportDeletes", usage.ExportDeletes);
			dictionary.Add("ExportUpdates", usage.ExportUpdates);
			sPReliabilityMonitor.Success(dictionary);
			return true;
		}
	}

	internal static DateTime? GetItemLastModificationDate(LdapConnection ldapConnection, string rootDn, Guid objectGuid)
	{
		byte[] bytes = objectGuid.ToByteArray();
		string text = BuildLdapFilterOctetString(bytes);
		string text2 = string.Format(CultureInfo.InvariantCulture, "({0}={1})", new object[2] { "objectGuid", text });
		SearchResponse searchResponse = null;
		try
		{
			SearchRequest searchRequest = new SearchRequest(rootDn, text2, System.DirectoryServices.Protocols.SearchScope.Subtree, (string[])null);
			AddExtendedControls(searchRequest);
			searchRequest.Attributes.AddRange(DirSyncAttributeNames.BookKeepingActiveDirectoryAttributes);
			searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
			if (searchResponse == null)
			{
				throw new ADImportInvalidDataException("GetItemLastModificationDate: SendRequest returned null response");
			}
			if (searchResponse.ResultCode == ResultCode.Referral && searchResponse.Referral.Length >= 1)
			{
				ULS.SendTraceTag(8762847u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetItemLastModificationDate: The LDAP search request was redirected: Original LdapServer '{0}', redirect '{1}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], searchResponse.Referral[0].Host);
				return null;
			}
			if (searchResponse.ResultCode != ResultCode.Success)
			{
				throw new ADImportInvalidDataException("ScanItemChanges: SendRequest returned failure code.  ResultCode: " + searchResponse.ResultCode.ToString() + ", ErrorMessage: " + searchResponse.ErrorMessage);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8762848u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "GetItemLastModificationDate: Exception thrown by LDAP Error Item request: LdapServer '{0}', rootDn '{1}', exception '{2}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, ex.ToString());
			return null;
		}
		try
		{
			if (searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
			{
				ULS.SendTraceTag(8762849u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetItemLastModificationDate: Got a searchResponse with '{0}' entries.", searchResponse.Entries.Count.ToString(CultureInfo.InvariantCulture));
				foreach (SearchResultEntry entry in searchResponse.Entries)
				{
					ULS.SendTraceTag(8762850u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetItemLastModificationDate: SearchResponse Entry #{0}, DN '{1}'.", searchResponse.Entries.IndexOf(entry), entry.DistinguishedName);
					DateTime? result = null;
					string value = string.Empty;
					if (Microsoft.Office.Server.UserProfiles.DS.TryGetStringAttributeValue(entry, "whenChanged", out value) && DateTime.TryParseExact(value, "yyyyMMddHHmmss.0Z", DateTimeFormatInfo.InvariantInfo, DateTimeStyles.RoundtripKind, out var result2))
					{
						result = result2;
						ULS.SendTraceTag(8762851u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetItemLastModificationDate: Retrieve the modified date of[{0}] for the item [{1}]", result2.ToString("s", CultureInfo.InvariantCulture), text2);
					}
					if (result.HasValue)
					{
						return result;
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(8762880u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "GetItemLastModificationDate: Exception in processing response: exception '{0}'", ex2.ToString());
		}
		return null;
	}
}
