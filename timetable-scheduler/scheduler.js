/**
 * Scheduler Engine
 * Handles constraint satisfaction and optimization for timetable scheduling.
 */

class TimetableScheduler {
  constructor(resources, departments, mappings, startDate, endDate, defaultAbsentDays, shiftHours = 8) {
    this.resources = resources; // Array of { id, name, absentDays: ['YYYY-MM-DD'], minHours, maxHours }
    this.departments = departments; // Array of { id, name, minHours, maxHours, minDaysPerResource, maxDaysPerResource }
    this.mappings = mappings; // Object: { resourceId: { deptId: boolean } }
    this.startDate = new Date(startDate);
    this.endDate = new Date(endDate);
    this.defaultAbsentDays = defaultAbsentDays; // Array of numbers [0..6] (0 = Sunday, 6 = Saturday)
    this.shiftHours = shiftHours;

    this.dates = this.generateDateList(this.startDate, this.endDate);
    this.numDays = this.dates.length;
  }

  generateDateList(start, end) {
    const list = [];
    let current = new Date(start);
    while (current <= end) {
      list.push(new Date(current).toISOString().split('T')[0]);
      current.setDate(current.getDate() + 1);
    }
    return list;
  }

  isDayAbsentByDefault(dateStr) {
    const day = new Date(dateStr).getDay();
    return this.defaultAbsentDays.includes(day);
  }

  /**
   * Evaluates a complete schedule and returns its violation penalty and a list of violations.
   * Schedule is represented as: assignments[dayIndex][deptId] = resourceId (or null)
   */
  evaluateSchedule(assignments) {
    const violations = [];
    let penalty = 0;

    // Track resource statistics
    // resourceStats[resourceId] = { totalHours: 0, deptDays: { deptId: 0 } }
    const resourceStats = {};
    this.resources.forEach(r => {
      resourceStats[r.id] = { totalHours: 0, deptDays: {} };
      this.departments.forEach(d => {
        resourceStats[r.id].deptDays[d.id] = 0;
      });
    });

    // Track department statistics
    // deptStats[deptId] = { totalHours: 0 }
    const deptStats = {};
    this.departments.forEach(d => {
      deptStats[d.id] = { totalHours: 0 };
    });

    // 1. Process daily assignments and check hard constraints (absence, mapping, double booking)
    for (let t = 0; t < this.numDays; t++) {
      const dateStr = this.dates[t];
      const resourcesAssignedToday = new Set();

      for (const dept of this.departments) {
        const rId = assignments[t][dept.id];
        if (!rId) continue;

        const resource = this.resources.find(r => r.id === rId);
        
        // Check double booking
        if (resourcesAssignedToday.has(rId)) {
          penalty += 10000;
          violations.push({
            type: 'Double Booking',
            reason: `${resource.name} is scheduled to multiple departments on ${dateStr}`,
            severity: 'hard'
          });
        }
        resourcesAssignedToday.add(rId);

        // Check feasibility mapping
        const isMapped = this.mappings[rId] && this.mappings[rId][dept.id];
        if (!isMapped) {
          penalty += 5000;
          violations.push({
            type: 'Infeasible Mapping',
            reason: `${resource.name} is not mapped/qualified to work in ${dept.name} but was scheduled on ${dateStr}`,
            severity: 'hard'
          });
        }

        // Check absence
        const isAbsent = resource.absentDays.includes(dateStr);
        if (isAbsent) {
          penalty += 8000;
          violations.push({
            type: 'Absenteeism Conflict',
            reason: `${resource.name} is scheduled on ${dateStr} but is marked as absent`,
            severity: 'hard'
          });
        }

        // Increment stats
        resourceStats[rId].totalHours += this.shiftHours;
        resourceStats[rId].deptDays[dept.id] = (resourceStats[rId].deptDays[dept.id] || 0) + 1;
        deptStats[dept.id].totalHours += this.shiftHours;
      }
    }

    // 2. Check Resource work hours constraints
    this.resources.forEach(r => {
      const stats = resourceStats[r.id];
      if (stats.totalHours < r.minHours) {
        const diff = r.minHours - stats.totalHours;
        penalty += diff * 100;
        violations.push({
          type: 'Resource Min Hours Not Met',
          reason: `${r.name} scheduled for ${stats.totalHours} hours, requires minimum ${r.minHours} hours (short by ${diff} hrs)`,
          severity: 'soft'
        });
      }
      if (stats.totalHours > r.maxHours) {
        const diff = stats.totalHours - r.maxHours;
        penalty += diff * 100;
        violations.push({
          type: 'Resource Max Hours Exceeded',
          reason: `${r.name} scheduled for ${stats.totalHours} hours, exceeds maximum ${r.maxHours} hours (over by ${diff} hrs)`,
          severity: 'soft'
        });
      }
    });

    // 3. Check Department work hours constraints
    this.departments.forEach(d => {
      const stats = deptStats[d.id];
      if (stats.totalHours < d.minHours) {
        const diff = d.minHours - stats.totalHours;
        penalty += diff * 100;
        violations.push({
          type: 'Department Min Hours Not Met',
          reason: `${d.name} scheduled for ${stats.totalHours} hours, requires minimum ${d.minHours} hours (short by ${diff} hrs)`,
          severity: 'soft'
        });
      }
      if (stats.totalHours > d.maxHours) {
        const diff = stats.totalHours - d.maxHours;
        penalty += diff * 100;
        violations.push({
          type: 'Department Max Hours Exceeded',
          reason: `${d.name} scheduled for ${stats.totalHours} hours, exceeds maximum ${d.maxHours} hours (over by ${diff} hrs)`,
          severity: 'soft'
        });
      }
    });

    // 4. Check Min/Max days per resource in department
    this.resources.forEach(r => {
      this.departments.forEach(d => {
        const days = resourceStats[r.id].deptDays[d.id] || 0;
        if (days > 0) { // Only check if assigned
          if (days < d.minDaysPerResource) {
            const diff = d.minDaysPerResource - days;
            penalty += diff * 200;
            violations.push({
              type: 'Min Days Per Resource Not Met',
              reason: `${r.name} scheduled in ${d.name} for ${days} days, requires minimum ${d.minDaysPerResource} days`,
              severity: 'soft'
            });
          }
          if (days > d.maxDaysPerResource) {
            const diff = days - d.maxDaysPerResource;
            penalty += diff * 200;
            violations.push({
              type: 'Max Days Per Resource Exceeded',
              reason: `${r.name} scheduled in ${d.name} for ${days} days, exceeds maximum ${d.maxDaysPerResource} days`,
              severity: 'soft'
            });
          }
        }
      });
    });

    return { penalty, violations };
  }

  /**
   * Solves the scheduling problem using backtracking.
   * Returns up to maxSchedules solutions.
   */
  solve(maxSchedules = 5) {
    const solutions = [];
    const currentAssignments = Array.from({ length: this.numDays }, () => {
      const obj = {};
      this.departments.forEach(d => { obj[d.id] = null; });
      return obj;
    });

    // Track state during backtracking search
    const resourceAssignmentsCount = {};
    const resourceDeptDays = {};
    const deptHours = {};
    
    this.resources.forEach(r => {
      resourceAssignmentsCount[r.id] = 0;
      resourceDeptDays[r.id] = {};
      this.departments.forEach(d => {
        resourceDeptDays[r.id][d.id] = 0;
      });
    });
    this.departments.forEach(d => {
      deptHours[d.id] = 0;
    });

    // Pre-calculate candidate lists for each (day, dept)
    const candidates = [];
    for (let t = 0; t < this.numDays; t++) {
      const dateStr = this.dates[t];
      candidates[t] = {};
      this.departments.forEach(d => {
        candidates[t][d.id] = this.resources.filter(r => {
          const isMapped = this.mappings[r.id] && this.mappings[r.id][d.id];
          const isAbsent = r.absentDays.includes(dateStr);
          return isMapped && !isAbsent;
        }).map(r => r.id);
        candidates[t][d.id].push(null);
      });
    }

    let backtrackCount = 0;
    const maxBacktracks = 20000;

    const backtrack = (dayIndex, deptIndex) => {
      backtrackCount++;
      if (backtrackCount > maxBacktracks) return;
      if (solutions.length >= maxSchedules) return;

      if (dayIndex === this.numDays) {
        const result = this.evaluateSchedule(currentAssignments);
        if (result.penalty === 0) {
          solutions.push({
            assignments: JSON.parse(JSON.stringify(currentAssignments)),
            penalty: 0,
            violations: []
          });
        }
        return;
      }

      const nextDay = deptIndex === this.departments.length - 1 ? dayIndex + 1 : dayIndex;
      const nextDept = deptIndex === this.departments.length - 1 ? 0 : deptIndex + 1;

      const deptId = this.departments[deptIndex].id;
      const dayCandidates = candidates[dayIndex][deptId];

      for (const rId of dayCandidates) {
        if (rId && Object.values(currentAssignments[dayIndex]).includes(rId)) {
          continue;
        }

        currentAssignments[dayIndex][deptId] = rId;
        if (rId) {
          resourceAssignmentsCount[rId]++;
          resourceDeptDays[rId][deptId]++;
          deptHours[deptId] += this.shiftHours;
        }

        backtrack(nextDay, nextDept);

        currentAssignments[dayIndex][deptId] = null;
        if (rId) {
          resourceAssignmentsCount[rId]--;
          resourceDeptDays[rId][deptId]--;
          deptHours[deptId] -= this.shiftHours;
        }

        if (solutions.length >= maxSchedules || backtrackCount > maxBacktracks) {
          return;
        }
      }
    };

    backtrack(0, 0);

    if (solutions.length === 0) {
      return this.runLocalSearch(maxSchedules);
    }

    return solutions;
  }

  runLocalSearch(maxSchedules) {
    const pool = [];
    const seenSchedules = new Set();

    for (let run = 0; run < maxSchedules * 3; run++) {
      let current = Array.from({ length: this.numDays }, () => {
        const obj = {};
        this.departments.forEach(d => { obj[d.id] = null; });
        return obj;
      });

      for (let t = 0; t < this.numDays; t++) {
        const dateStr = this.dates[t];
        const busyToday = new Set();
        const shuffledDepts = [...this.departments].sort(() => Math.random() - 0.5);

        for (const dept of shuffledDepts) {
          const eligible = this.resources.filter(r => {
            return this.mappings[r.id]?.[dept.id] && !r.absentDays.includes(dateStr) && !busyToday.has(r.id);
          });
          
          if (eligible.length > 0 && Math.random() > 0.1) {
            const chosen = eligible[Math.floor(Math.random() * eligible.length)];
            current[t][dept.id] = chosen.id;
            busyToday.add(chosen.id);
          }
        }
      }

      let currentEval = this.evaluateSchedule(current);
      let temp = 100.0;
      const coolingRate = 0.95;
      let iterations = 1000;

      while (temp > 0.1 && iterations > 0) {
        const nextNeighbour = JSON.parse(JSON.stringify(current));
        const t = Math.floor(Math.random() * this.numDays);
        const depts = this.departments;
        const d1 = depts[Math.floor(Math.random() * depts.length)];

        const busyToday = new Set();
        depts.forEach(d => {
          if (d.id !== d1.id && nextNeighbour[t][d.id]) {
            busyToday.add(nextNeighbour[t][d.id]);
          }
        });

        const eligible = this.resources.filter(r => {
          return this.mappings[r.id]?.[d1.id] && !r.absentDays.includes(this.dates[t]) && !busyToday.has(r.id);
        });

        if (eligible.length > 0) {
          const r = eligible[Math.floor(Math.random() * eligible.length)];
          nextNeighbour[t][d1.id] = Math.random() > 0.15 ? r.id : null;
        } else {
          nextNeighbour[t][d1.id] = null;
        }

        const nextEval = this.evaluateSchedule(nextNeighbour);

        if (nextEval.penalty < currentEval.penalty || Math.random() < Math.exp((currentEval.penalty - nextEval.penalty) / temp)) {
          current = nextNeighbour;
          currentEval = nextEval;
        }

        temp *= coolingRate;
        iterations--;
      }

      const key = JSON.stringify(current);
      if (!seenSchedules.has(key)) {
        seenSchedules.add(key);
        pool.push({
          assignments: current,
          penalty: currentEval.penalty,
          violations: currentEval.violations
        });
      }
    }

    pool.sort((a, b) => a.penalty - b.penalty);
    return pool.slice(0, maxSchedules);
  }
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = TimetableScheduler;
} else {
  window.TimetableScheduler = TimetableScheduler;
}
