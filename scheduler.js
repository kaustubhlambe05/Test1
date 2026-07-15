/**
 * Optimal Scheduler Solver
 */
class OptimalScheduler {
    constructor(config) {
        this.resources = config.resources; // Array of { name, department, maxHours, absentDates }
        this.startDate = new Date(config.startDate);
        this.endDate = new Date(config.endDate);
        this.defaultAbsentDays = config.defaultAbsentDays; // Array of day indices, e.g. [0, 6]
        this.dailyShiftHours = config.dailyShiftHours;
        this.minDeptHours = config.minDeptHours;
        this.minResourceDays = config.minResourceDays;

        this.dates = this.generateDates();
        this.departments = [...new Set(this.resources.map(r => r.department))];
        this.resourceNames = [...new Set(this.resources.map(r => r.name))];
    }

    generateDates() {
        const list = [];
        let curr = new Date(this.startDate);
        while (curr <= this.endDate) {
            list.push(new Date(curr));
            curr.setDate(curr.getDate() + 1);
        }
        return list;
    }

    isDateAbsent(date, resourceName) {
        // 1. Check default weekly absent days (e.g., Sat/Sun)
        const dayOfWeek = date.getDay();
        if (this.defaultAbsentDays.includes(dayOfWeek)) {
            return true;
        }

        // 2. Check resource-specific absent dates
        const resourceMappings = this.resources.filter(r => r.name === resourceName);
        for (const mapping of resourceMappings) {
            for (const absentDate of mapping.absentDates) {
                if (absentDate.getFullYear() === date.getFullYear() &&
                    absentDate.getMonth() === date.getMonth() &&
                    absentDate.getDate() === date.getDate()) {
                    return true;
                }
            }
        }
        return false;
    }

    solve() {
        // Output structures
        // schedule[dateString][resourceName] = departmentName
        const schedule = {};
        const violations = [];

        // Initialize empty schedule structure
        this.dates.forEach(d => {
            const dateStr = d.toISOString().split('T')[0];
            schedule[dateStr] = {};
        });

        // Track allocations
        const resourceDeptDays = {}; // { resourceName: { deptName: count } }
        this.resourceNames.forEach(r => {
            resourceDeptDays[r] = {};
            this.departments.forEach(dept => {
                resourceDeptDays[r][dept] = 0;
            });
        });

        // Map max allowed days for each resource-department pair
        const resourceDeptMaxDays = {};
        this.resources.forEach(r => {
            if (!resourceDeptMaxDays[r.name]) {
                resourceDeptMaxDays[r.name] = {};
            }
            resourceDeptMaxDays[r.name][r.department] = Math.floor(r.maxHours / this.dailyShiftHours);
        });

        // Track how many hours each department gets
        const deptTotalHours = () => {
            const totals = {};
            this.departments.forEach(dept => {
                let count = 0;
                this.dates.forEach(d => {
                    const dateStr = d.toISOString().split('T')[0];
                    Object.values(schedule[dateStr]).forEach(assignedDept => {
                        if (assignedDept === dept) count++;
                    });
                });
                totals[dept] = count * this.dailyShiftHours;
            });
            return totals;
        };

        // Greedy constructive scheduling approach
        // We try to fill the schedule date by date.
        // For each date, we find which resources are available and attempt to assign them to their mapped departments.
        // To avoid exceeding max capacity, we prioritize assignments for resources/depts that have high demands.
        
        for (const date of this.dates) {
            const dateStr = date.toISOString().split('T')[0];
            
            // Find available resources on this date
            const availableResources = this.resourceNames.filter(r => !this.isDateAbsent(date, r));

            // Shuffle available resources to avoid bias
            availableResources.sort(() => Math.random() - 0.5);

            for (const resName of availableResources) {
                // Find what departments this resource is mapped to
                const mappedDepts = this.resources
                    .filter(r => r.name === resName)
                    .map(r => r.department);

                // Find a department to assign this resource to on this day
                // Pick the department that needs hours the most and hasn't exceeded resource max limits
                let bestDept = null;
                let highestNeed = -Infinity;

                for (const dept of mappedDepts) {
                    const maxAllowedDays = (resourceDeptMaxDays[resName] && resourceDeptMaxDays[resName][dept]) || 0;
                    const assignedDays = resourceDeptDays[resName][dept] || 0;

                    if (assignedDays < maxAllowedDays) {
                        const currentDeptHours = deptTotalHours()[dept] || 0;
                        const need = this.minDeptHours - currentDeptHours;
                        if (need > highestNeed) {
                            highestNeed = need;
                            bestDept = dept;
                        }
                    }
                }

                if (bestDept) {
                    schedule[dateStr][resName] = bestDept;
                    resourceDeptDays[resName][bestDept] = (resourceDeptDays[resName][bestDept] || 0) + 1;
                }
            }
        }

        // Post-Processing / Constraint relaxation and violation logging
        // Check for violations:
        // 1. Check if resource was scheduled for less than minResourceDays (if scheduled at all)
        this.resourceNames.forEach(resName => {
            this.departments.forEach(dept => {
                const assigned = resourceDeptDays[resName][dept] || 0;
                if (assigned > 0 && assigned < this.minResourceDays) {
                    violations.push({
                        type: 'MIN_RESOURCE_DAYS',
                        message: `Resource '${resName}' assigned to '${dept}' for ${assigned} days, which is less than the required minimum of ${this.minResourceDays} days.`
                    });
                }
            });
        });

        // 2. Check if departments met minimum required hours
        const finalDeptHours = deptTotalHours();
        this.departments.forEach(dept => {
            if (finalDeptHours[dept] < this.minDeptHours) {
                violations.push({
                    type: 'MIN_DEPARTMENT_HOURS',
                    message: `Department '${dept}' received only ${finalDeptHours[dept]} hours, failing to meet the minimum threshold of ${this.minDeptHours} hours.`
                });
            }
        });

        return {
            schedule,
            violations
        };
    }
}
