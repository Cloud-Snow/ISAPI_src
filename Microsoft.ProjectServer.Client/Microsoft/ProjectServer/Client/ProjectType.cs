namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the type of project.</summary>
public enum ProjectType
{
	/// <summary>Value=0. Internal only; do not use.</summary>
	MinRequestValue = 0,
	/// <summary>Value=-1. The project type is not specified.</summary>
	NotSpecified = -1,
	/// <summary>Value=0. A standard project.</summary>
	Project = 0,
	/// <summary>Value=1. A project that is used as a template when creating other projects.</summary>
	Template = 1,
	/// <summary>Value=2. The enterprise global project.</summary>
	Global = 2,
	/// <summary>Value=3. The enterprise resource pool.</summary>
	ResGlobal = 3,
	/// <summary>Value=4. Deprecated, do not use.</summary>
	LightWeightProject = 4,
	/// <summary>Value=5. A subproject.</summary>
	InsertedProject = 5,
	/// <summary>Value=6. A master project, which contains one or more subprojects.</summary>
	MasterProject = 6,
	/// <summary>Value=7. Timesheet administrative project, used in upgrades from Microsoft Office Project Server 2007. For more information, see the Reporting database schema reference.</summary>
	TimesheetAdminProject = 7,
	/// <summary>Value=100. Internal only; do not use.</summary>
	NewProject = 100,
	/// <summary>Value=101. Internal only; do not use.</summary>
	NewTemplate = 101,
	/// <summary>Value=102. Internal only; do not use.</summary>
	NewGlobal = 102,
	/// <summary>Value=103. Internal only; do not use.</summary>
	NewResGlobal = 103,
	/// <summary>Value=1000. Internal only; do not use.</summary>
	InactiveProject = 1000,
	/// <summary>Value=1001. Internal only; do not use.</summary>
	InactiveTemplate = 1001,
	/// <summary>Value=1002. Internal only; do not use.</summary>
	InactiveGlobal = 1002,
	/// <summary>Value=100. Internal only; do not use.</summary>
	NewOffset = 100,
	/// <summary>Value=1000. Internal only; do not use.</summary>
	InactiveOffset = 1000,
	/// <summary>Value=101. Internal only; do not use.</summary>
	MaxRequestValue = 101
}
