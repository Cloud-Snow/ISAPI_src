namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the queue message type, for sending a job to the Project Server Queue System.</summary>
public enum QueueMsgType
{
	/// <summary>Value=0. Unknown queue message type.</summary>
	Unknown,
	/// <summary>Value=1. Save jobs in the queue.</summary>
	ACProjectSave,
	/// <summary>Value=2. Do an Active Directory Domain Services synchronization for enterprise resource planning.</summary>
	AdSyncERP,
	/// <summary>Value=3. Do an Active Directory Domain Services synchronization group.</summary>
	AdSyncGroup,
	/// <summary>Value=4. Archive the security categories.</summary>
	ArchiveCategories,
	/// <summary>Value=5. Archive the custom fields.</summary>
	ArchiveCustomFields,
	/// <summary>Value=6. Archive the enterprise global data.</summary>
	ArchiveGlobalProject,
	/// <summary>Value=7. Archive the enterprise resources.</summary>
	ArchiveResources,
	/// <summary>Value=8. Archive the system settings.</summary>
	ArchiveSystemSettings,
	/// <summary>Value=9.Archive the views.</summary>
	ArchiveViews,
	/// <summary>Value=10. Increase the job priority.</summary>
	BumpPriority,
	/// <summary>Value=11. Make a Cube Build Service project congregation.</summary>
	CBSProjRendezvous,
	/// <summary>Value=12. Make the Cube Build Service request.</summary>
	CBSRequest,
	/// <summary>Value=13. Create the Cube Build Service timesheet congregation.</summary>
	CBSTsRendezvous,
	/// <summary>Value=14. Obsolete. Not used in Project Server 2010 or Project Server "15". Create the project proposal.</summary>
	CreateProposalProject,
	/// <summary>Value=15. Create the SharePoint site.</summary>
	CreateWssSite,
	/// <summary>Value=16. Delete the SharePoint site.</summary>
	DeleteWssSite,
	/// <summary>Value=17. Obsolete. Not used in Project Server 2010 or Project Server "15". Upgrade the SharePoint project to a Project Server project.</summary>
	LWPUpgradeToProject,
	/// <summary>Value=18. Send the notification message.</summary>
	NotificationMessage,
	/// <summary>Value=19. Archive the project.</summary>
	ProjectArchive,
	/// <summary>Value=20. Set the project archive retention policy to delete.</summary>
	ProjectArchiveRetentionDelete,
	/// <summary>Value=21. Check in the project.</summary>
	ProjectCheckIn,
	/// <summary>Value=22. Create the project.</summary>
	ProjectCreate,
	/// <summary>Value=23. Delete the project.</summary>
	ProjectDelete,
	/// <summary>Value=24. Publish the project.</summary>
	ProjectPublish,
	/// <summary>Value=25. Rename the project.</summary>
	ProjectRename,
	/// <summary>Value=26. Restore the project from the Archive database.</summary>
	ProjectRestore,
	/// <summary>Value=27. Undo the project publication.</summary>
	ProjectReversePublish,
	/// <summary>Value=28. Update the project.</summary>
	ProjectUpdate,
	/// <summary>Value=29. Update the project team.</summary>
	ProjectUpdateTeam,
	/// <summary>Value=30. Publish the notifications.</summary>
	PublishNotifications,
	/// <summary>Value=31. Clean the queue.</summary>
	QueueCleanup,
	/// <summary>Value=32. Synchronize the cube settings with the Reporting database.</summary>
	ReportingAttributeCubeSettingsSync,
	/// <summary>Value=33. Synchronize the base calendar with the Reporting database.</summary>
	ReportingBaseCalendarSync,
	/// <summary>Value=34. Synchronize the custom field metadata with the Reporting database.</summary>
	ReportingCustomFieldMetadataSync,
	/// <summary>Value=35. Refresh the user view entity with the Reporting database.</summary>
	ReportingEntityUserViewRefresh,
	/// <summary>Value=36. Synchronize the fiscal periods with the Reporting database.</summary>
	ReportingFiscalPeriodsSync,
	/// <summary>Value=37. Synchronize the lookup table with the Reporting database.</summary>
	ReportingLookupTableSync,
	/// <summary>Value=38. Delete the project in the Reporting database.</summary>
	ReportingProjectDelete,
	/// <summary>Value=39. Mark the project as published in the Reporting database.</summary>
	ReportingProjectPublish,
	/// <summary>Value=40. Synchronize the resource capacity range with the Reporting database.</summary>
	ReportingResourcesCapacityRangeSync,
	/// <summary>Value=41. Synchronize the resource data with the Reporting database.</summary>
	ReportingResourceSync,
	/// <summary>Value=42. Adjust the timesheet data in the Reporting database.</summary>
	ReportingTimesheetAdjust,
	/// <summary>Value=43. Synchronize the timesheet class with the Reporting database.</summary>
	ReportingTimesheetClassSync,
	/// <summary>Value=44. Delete the timesheet in the Reporting database.</summary>
	ReportingTimesheetDelete,
	/// <summary>Value=45. Delete the timesheet period in the Reporting database.</summary>
	ReportingTimesheetPeriodDelete,
	/// <summary>Value=46. Synchronize the timesheet period with the Reporting database.</summary>
	ReportingTimesheetPeriodSync,
	/// <summary>Value=47. Save the timesheet in the Reporting database.</summary>
	ReportingTimesheetSave,
	/// <summary>Value=48. Synchronize the timesheet status with the Reporting database.</summary>
	ReportingTimesheetStatusSync,
	/// <summary>Value=49. Synchronize the SharePoint data with the Reporting database.</summary>
	ReportingWSSSync,
	/// <summary>Value=50. Check in the resource plan.</summary>
	ResourcePlanCheckIn,
	/// <summary>Value=51. Delete the resource plan.</summary>
	ResourcePlanDelete,
	/// <summary>Value=52. Publish the resource plan.</summary>
	ResourcePlanPublish,
	/// <summary>Value=53. Save the resource plan.</summary>
	ResourcePlanSave,
	/// <summary>Value=54. Restore the security categories.</summary>
	RestoreCategories,
	/// <summary>Value=55. Restore the custom fields.</summary>
	RestoreCustomFields,
	/// <summary>Value=56. Restore the enterprise global project data.</summary>
	RestoreGlobalProject,
	/// <summary>Value=57. Restore the resources.</summary>
	RestoreResources,
	/// <summary>Value=58. Restore the system settings.</summary>
	RestoreSystemSettings,
	/// <summary>Value=59. Restore the views.</summary>
	RestoreViews,
	/// <summary>Value=60. Process all rules.</summary>
	RulesProcessAll,
	/// <summary>Value=61. Automatically process all rules for the manager.</summary>
	RulesProcessAllAutoForManager,
	/// <summary>Value=62. Process all rules for the manager.</summary>
	RulesProcessAllForManager,
	/// <summary>Value=63. Process the single rule for the manager.</summary>
	RulesProcessSingleForManager,
	/// <summary>Value=64. Approve the status.</summary>
	StatusApproval,
	/// <summary>Value=65. Internal use only.</summary>
	Timer1,
	/// <summary>Value=66. Internal use only.</summary>
	Timer10,
	/// <summary>Value=67. Internal use only.</summary>
	Timer2,
	/// <summary>Value=68. Internal use only.</summary>
	Timer3,
	/// <summary>Value=69. Internal use only.</summary>
	Timer4,
	/// <summary>Value=70. Internal use only.</summary>
	Timer5,
	/// <summary>Value=71. Internal use only.</summary>
	Timer6,
	/// <summary>Value=72. Internal use only.</summary>
	Timer7,
	/// <summary>Value=73. Internal use only.</summary>
	Timer8,
	/// <summary>Value=74. Internal use only.</summary>
	Timer9,
	/// <summary>Value=75. Internal use only. Send a timer message.</summary>
	TimerMessage,
	/// <summary>Value=76. Internal use only.</summary>
	TimerRzNotify,
	/// <summary>Value=77. Internal use only.</summary>
	TimerRzProj,
	/// <summary>Value=78. Internal use only.</summary>
	TimerRzTS,
	/// <summary>Value=79. Send the timesheet message.</summary>
	TimesheetMessage,
	/// <summary>Value=80. Delete the timesheet.</summary>
	TimesheetDelete,
	/// <summary>Value=81. Recall the timesheet.</summary>
	TimesheetRecall,
	/// <summary>Value=82. Review the timesheet.</summary>
	TimesheetReview,
	/// <summary>Value=83. Submit the timesheet.</summary>
	TimesheetSubmit,
	/// <summary>Value=84. Update the timesheet.</summary>
	TimesheetUpdate,
	/// <summary>Value=85. Synchronize the enterprise global data with the Reporting database.</summary>
	ReportingSyncGlobalData,
	/// <summary>Value=86. Obsolete. Not used for development with Project Server. Synchronize membership for the SharePoint site.</summary>
	SynchronizeMembershipForWssSite,
	/// <summary>Value=86. Obsolete. Not used for development with Project Server. Synchronize membership for the SharePoint site.</summary>
	SynchronizeSingleUserMembershipInWss,
	/// <summary>Value=88. Refresh the Reporting database.</summary>
	ReportingRefresh,
	/// <summary>Value=89. Obsolete. Not used in Project Server "15". Update the scheduled project.</summary>
	UpdateScheduledProject,
	/// <summary>Value=90. Start the workflow.</summary>
	WorkflowStartWorkflow,
	/// <summary>Value=91. Delete the project portfolio analysis.</summary>
	AnalysisDelete,
	/// <summary>Value=92. Create the project portfolio analysis.</summary>
	AnalysisCreate,
	/// <summary>Value=93. Update the project portfolio analysis.</summary>
	AnalysisUpdate,
	/// <summary>Value=94. Create the Planner solution.</summary>
	PlannerSolutionCreate,
	/// <summary>Value=95. Delete the Planner solution.</summary>
	PlannerSolutionDelete,
	/// <summary>Value=96. Create the Optimizer solution.</summary>
	OptimizerSolutionCreate,
	/// <summary>Value=97. Delete the Optimizer solution.</summary>
	OptimizerSolutionDelete,
	/// <summary>Value=98. Approve the timesheet line.</summary>
	TimesheetLineApproval,
	/// <summary>Value=99. Set the periodic tasks.</summary>
	PeriodicTasks,
	/// <summary>Value=100. Update the project impacts in a project detail page.</summary>
	PDPUpdateProjectImpacts,
	/// <summary>Value=101. Synchronize tasks with Microsoft Exchange.</summary>
	ExchangeSyncTasks,
	/// <summary>Value=102. Synchronize the cube department with the Reporting database.</summary>
	ReportingAttributeCubeDepartmentSync,
	/// <summary>Value=103. Aggregate the timesheet project in the Reporting database.</summary>
	ReportingTimesheetProjectAggregation,
	/// <summary>Value=104. Upgrade the timesheet assignments in the Reporting database.</summary>
	ReportingTimesheetAssignmentsUpgrade,
	/// <summary>Value=105. Send a notification of the workflow check in.</summary>
	WorkflowCheckinNotify,
	/// <summary>Value=106. Change the workflow.</summary>
	WorkflowChangeWorkflow,
	/// <summary>Value=107. Publish the project summary.</summary>
	ProjectPublishSummary,
	/// <summary>Value=108. Synchronize the OLAP database settings for reporting.</summary>
	ReportingOlapDatabaseSettingsSync,
	/// <summary>Value=109. Synchronize the workflow metadata with the Reporting database.</summary>
	ReportingWorkflowMetadataSync,
	/// <summary>Value=110. Synchronize the workflow project data with the Reporting database.</summary>
	ReportWorkflowProjectDataSync,
	/// <summary>Value=111. Synchronize the enterprise project template with the Reporting database.</summary>
	ReportEptSync,
	/// <summary>Value=112. Synchronize the published project summary with the Reporting database.</summary>
	ReportingSummaryPublish,
	/// <summary>Value=113. Synchronize the solution committed decision with the Reporting database.</summary>
	ReportingSolutionCommitedDecisionSync,
	/// <summary>Value=114. Send a notification of the workflow commit action.</summary>
	WorkflowCommitNotify,
	/// <summary>Value=115. Refresh the timesheet assignments in the Reporting database.</summary>
	ReportingTimesheetAssignmentsRefresh,
	/// <summary>Value=116. Update the project site path.</summary>
	UpdateProjectSitePath,
	/// <summary>Value=117. Obsolete. Not used for development with Project Server. Add the single user membership in SharePoint Server.</summary>
	AddSingleUserMembershipInWss,
	/// <summary>Value=118. Obsolete. Not used for development with Project Server. Delete the single user membership in SharePoint.</summary>
	DeleteSingleUserMembershipInWss,
	/// <summary>Value=119. Update resource nonworking time in the timesheet.</summary>
	TimeSheetUpdateResourceNonWorkingTime,
	/// <summary>Value=120. Obsolete. Not used in Project Server "15". Synchronize the enterprise entities in the project.</summary>
	SyncProjectEnterpriseEntities,
	/// <summary>Value=121. End of the queue messages. Internal use only.</summary>
	LastMessage,
	/// <summary>Value=122. Synchronize the resource calendar with out of office periods in Microsoft Exchange.</summary>
	ExchangeCalOofSync,
	/// <summary>Value=123. Prepare to synchronize the global Project Server permission.</summary>
	PreparePSPermissionSynchronization,
	/// <summary>Value=124. Synchronize the Project Web App site with the Project Server Permission.</summary>
	PSPermissionSynchronizePWASite,
	/// <summary>Value=125. Synchronize the Project Server permission with the project site.</summary>
	PSPermissionSynchronizeProjectSite,
	/// <summary>Value=126. Prepare to synchronize the project-level permission.</summary>
	PreparePSProjectPermissionSynchronization,
	/// <summary />
	ScheduleWebPartSave,
	/// <summary />
	ProjectImportTaskList,
	TimesheetUpdateSRAForResource,
	ActiveMonitorCheck,
	ManagedModeTaskSynchronization,
	ResourcePlanMigrate
}
