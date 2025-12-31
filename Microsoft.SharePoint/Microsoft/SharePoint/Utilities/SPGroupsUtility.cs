using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal static class SPGroupsUtility
{
	internal enum AddToGroupResult
	{
		SUCCESS,
		FAILURE,
		ALREADY_MEMBER
	}

	internal static Guid GetGroupId(SPWeb web)
	{
		if (web.AllProperties["GroupId"] is string input)
		{
			Guid result = Guid.Empty;
			if (!Guid.TryParse(input, out result))
			{
				return Guid.Empty;
			}
			return result;
		}
		return Guid.Empty;
	}

	internal static bool GetMembershipStatus(string principalName, Guid groupId, out bool isMember, out bool isOwner)
	{
		isMember = false;
		isOwner = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetMembershipStatus", TaggingUtilities.ReserveTag(8915035u), TaggingUtilities.ReserveTag(8915036u), TaggingUtilities.ReserveTag(8915037u));
		try
		{
			DirectorySession directorySession = new DirectorySession();
			UserRequestSchema userRequestSchema = new UserRequestSchema();
			userRequestSchema.Properties.Add(User.BuiltInSchema.Properties.Id);
			userRequestSchema.Links.Add(new LinkRequestSchema
			{
				Name = User.BuiltInSchema.Links.Membership
			});
			userRequestSchema.Links.Add(new LinkRequestSchema
			{
				Name = User.BuiltInSchema.Links.Ownership
			});
			KeyValuePair<string, object>[] properties = new KeyValuePair<string, object>[1]
			{
				new KeyValuePair<string, object>(DirectoryObject.BuiltInSchema.Properties.PrincipalName, principalName)
			};
			IEnumerable<User> users = directorySession.GetUsers(properties, MatchOption.Exact, userRequestSchema);
			if (users != null)
			{
				IEnumerator<User> enumerator = users.GetEnumerator();
				if (enumerator != null)
				{
					if (enumerator.MoveNext())
					{
						User current = enumerator.Current;
						if (current != null)
						{
							if (!enumerator.MoveNext())
							{
								if (current.Membership.Contains(groupId))
								{
									isMember = true;
								}
								if (current.Ownership.Contains(groupId))
								{
									isOwner = true;
								}
								return true;
							}
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915038u), "GetMembershipStatus:multiple users returned");
						}
						else
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915039u), "GetMembershipStatus:user null");
						}
					}
					else
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915040u), "GetMembershipStatus:usersEnumerable empty");
					}
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915041u), "GetMembershipStatus:usersEnumerable null");
				}
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915042u), "GetMembershipStatus:usersEnumerator null");
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915043u), ex);
			isMember = false;
			isOwner = false;
		}
		return false;
	}

	internal static AddToGroupResult TryAddToGroup(string principalName, Guid groupId)
	{
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TryAddToGroup", TaggingUtilities.ReserveTag(8915072u), TaggingUtilities.ReserveTag(8915073u), TaggingUtilities.ReserveTag(8915074u)))
		{
			try
			{
				DirectorySession directorySession = new DirectorySession();
				Guid userId = directorySession.GetUserId(DirectoryObject.BuiltInSchema.Properties.PrincipalName, principalName);
				if (userId != Guid.Empty)
				{
					GroupRequestSchema groupRequestSchema = new GroupRequestSchema();
					groupRequestSchema.Properties.Add(Group.BuiltInSchema.Properties.IsPublic);
					groupRequestSchema.Resources.Add(Group.BuiltInSchema.Resources.InboxUrl);
					groupRequestSchema.Links.Add(new LinkRequestSchema
					{
						Name = Group.BuiltInSchema.Links.Members,
						IncludeTotalCount = true
					});
					groupRequestSchema.Links.Add(new LinkRequestSchema
					{
						Name = Group.BuiltInSchema.Links.MembershipRequests,
						IncludeTotalCount = true
					});
					Group obj = directorySession.GetGroup(groupId, groupRequestSchema);
					if (obj != null)
					{
						if (obj.IsPublic)
						{
							ULS.SendTraceTag(8915075u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "TryAddToGroup:Adding to public group");
							if (obj.Members.Contains(userId))
							{
								sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8915076u), "TryAddToGroup:membership already exists");
								return AddToGroupResult.ALREADY_MEMBER;
							}
							obj.Members.Add(userId);
							obj.Commit();
							sPReliabilityMonitor.Success();
							return AddToGroupResult.SUCCESS;
						}
						ULS.SendTraceTag(8915077u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "TryAddToGroup:Adding to private group");
						if (obj.Members.Contains(userId))
						{
							sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8915078u), "TryAddToGroup:membership or request already exists");
							return AddToGroupResult.ALREADY_MEMBER;
						}
						obj.MembershipRequests.Add(userId);
						obj.Commit();
						sPReliabilityMonitor.Success();
						return AddToGroupResult.SUCCESS;
					}
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915079u), "TryAddToGroup:Could not retrieve group");
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915080u), "TryAddToGroup:Could not retrieve userId");
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8915081u), ex);
			}
		}
		return AddToGroupResult.FAILURE;
	}
}
