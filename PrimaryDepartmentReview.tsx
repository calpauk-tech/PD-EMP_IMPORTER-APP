import React, { useState, useMemo, useRef, useEffect } from 'react';
import {
    AlertTriangle,
    CheckCircle2,
    Search,
    Sparkles,
    RotateCcw,
    ArrowLeft,
    ArrowRight,
    Star,
    ChevronDown,
    Filter,
    Layers,
    Building2,
    X,
    Check
} from 'lucide-react';
import type { Department, Employee } from './types';

export const DEPT_KEY_PREFIX = 'UPDATE - Department - ';

export function isDeptColumnKey(key: string): boolean {
    const lower = key.trim().toLowerCase();
    return lower.startsWith('department - ') || lower.startsWith('update - department - ') || lower.startsWith('import - department - ');
}

export function extractDeptNameFromKey(key: string): string {
    return key.trim().replace(/^(?:(?:update|import)\s*-\s*)?department\s*-\s*/i, '').trim();
}

export interface RowDepartmentAnalysis {
    assignedDepts: { colKey: string; deptName: string; isPrimary: boolean }[];
    removedDepts: { colKey: string; deptName: string }[];
    primaryDeptName: string | null;
}

export function analyzeRowDepartments(row: any, orderedDeptCols: string[]): RowDepartmentAnalysis {
    const assignedDepts: { colKey: string; deptName: string; isPrimary: boolean }[] = [];
    const removedDepts: { colKey: string; deptName: string }[] = [];
    let primaryDeptName: string | null = null;
    const seenLower = new Set<string>();

    const processKey = (colKey: string) => {
        if (!isDeptColumnKey(colKey)) return;
        const deptName = extractDeptNameFromKey(colKey);
        const lowerDept = deptName.toLowerCase();
        if (!lowerDept || seenLower.has(lowerDept)) return;
        seenLower.add(lowerDept);

        const raw = row[colKey];
        if (raw === undefined || raw === null) return;
        const val = String(raw).trim();
        if (!val) return;

        const lowerVal = val.toLowerCase();
        if (lowerVal === 'xx') {
            assignedDepts.push({ colKey, deptName, isPrimary: true });
            if (!primaryDeptName) primaryDeptName = deptName;
        } else if (lowerVal === 'x') {
            assignedDepts.push({ colKey, deptName, isPrimary: false });
        }
    };

    orderedDeptCols.forEach(processKey);
    Object.keys(row || {}).forEach(processKey);

    return { assignedDepts, removedDepts, primaryDeptName };
}

export interface PrimaryDepartmentSummary {
    totalRows: number;
    withPrimaryCount: number;
    withoutPrimaryCount: number;
    singleDeptNoPrimaryCount: number;
    multiDeptNoPrimaryCount: number;
    noDeptNoPrimaryCount: number;
}

export function analyzePrimaryDepartmentsSummary(rows: any[], orderedDeptCols: string[]): PrimaryDepartmentSummary {
    let withPrimaryCount = 0;
    let withoutPrimaryCount = 0;
    let singleDeptNoPrimaryCount = 0;
    let multiDeptNoPrimaryCount = 0;
    let noDeptNoPrimaryCount = 0;

    rows.forEach(row => {
        const { assignedDepts, primaryDeptName } = analyzeRowDepartments(row, orderedDeptCols);
        if (primaryDeptName) {
            withPrimaryCount++;
        } else {
            withoutPrimaryCount++;
            if (assignedDepts.length === 1) {
                singleDeptNoPrimaryCount++;
            } else if (assignedDepts.length > 1) {
                multiDeptNoPrimaryCount++;
            } else {
                noDeptNoPrimaryCount++;
            }
        }
    });

    return {
        totalRows: rows.length,
        withPrimaryCount,
        withoutPrimaryCount,
        singleDeptNoPrimaryCount,
        multiDeptNoPrimaryCount,
        noDeptNoPrimaryCount
    };
}

interface MissingPrimaryDepartmentModalProps {
    isOpen: boolean;
    summary: PrimaryDepartmentSummary;
    onContinueWithoutChanges: () => void;
    onReview: () => void;
}

export const MissingPrimaryDepartmentModal: React.FC<MissingPrimaryDepartmentModalProps> = ({
    isOpen,
    summary,
    onContinueWithoutChanges,
    onReview
}) => {
    if (!isOpen) return null;

    return (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-gray-900/50 backdrop-blur-sm p-4">
            <div className="bg-white rounded-xl shadow-2xl max-w-lg w-full p-6 border border-gray-100">
                <div className="w-14 h-14 bg-amber-100 text-amber-600 rounded-full flex items-center justify-center mx-auto mb-4">
                    <AlertTriangle className="w-7 h-7" />
                </div>

                <h3 className="text-xl font-bold text-gray-900 text-center mb-2">
                    Some rows do not have any Primary Department set
                </h3>

                <p className="text-sm text-gray-600 text-center mb-5 leading-relaxed">
                    <strong>{summary.withoutPrimaryCount}</strong> of <strong>{summary.totalRows}</strong> employee row{summary.totalRows === 1 ? '' : 's'} do not have a Primary Department (<code className="px-1.5 py-0.5 bg-gray-100 rounded text-gray-800 font-mono text-xs">xx</code>) set in the uploaded Department columns.
                </p>

                <div className="bg-gray-50 border border-gray-200 rounded-lg p-3.5 mb-6 space-y-1.5 text-sm">
                    <div className="flex items-center justify-between text-gray-700">
                        <span>Rows with a Primary Department (<code className="font-mono text-xs">xx</code>)</span>
                        <span className="font-semibold text-emerald-700">{summary.withPrimaryCount}</span>
                    </div>
                    {summary.singleDeptNoPrimaryCount > 0 && (
                        <div className="flex items-center justify-between text-gray-700">
                            <span>Missing Primary — 1 department set in row</span>
                            <span className="font-semibold text-amber-700">{summary.singleDeptNoPrimaryCount}</span>
                        </div>
                    )}
                    {summary.multiDeptNoPrimaryCount > 0 && (
                        <div className="flex items-center justify-between text-gray-700">
                            <span>Missing Primary — Multiple departments set in row</span>
                            <span className="font-semibold text-amber-700">{summary.multiDeptNoPrimaryCount}</span>
                        </div>
                    )}
                    {summary.noDeptNoPrimaryCount > 0 && (
                        <div className="flex items-center justify-between text-gray-700">
                            <span>Missing Primary — No departments set in row</span>
                            <span className="font-semibold text-gray-600">{summary.noDeptNoPrimaryCount}</span>
                        </div>
                    )}
                </div>

                <div className="flex flex-col sm:flex-row gap-3 justify-end">
                    <button
                        type="button"
                        onClick={onContinueWithoutChanges}
                        className="w-full sm:w-auto px-4 py-2.5 rounded-lg border border-gray-300 bg-white text-gray-700 font-semibold text-sm hover:bg-gray-50 transition-colors text-center"
                    >
                        Primary Departments are not in use
                    </button>
                    <button
                        type="button"
                        onClick={onReview}
                        className="w-full sm:w-auto px-5 py-2.5 rounded-lg bg-blue-600 text-white font-semibold text-sm hover:bg-blue-700 transition-colors shadow-sm text-center whitespace-nowrap"
                    >
                        Let me review
                    </button>
                </div>
            </div>
        </div>
    );
};

interface DeptPickerDropdownProps {
    departments: Department[];
    mappedDeptNamesLower: Set<string>;
    value: string;
    onChange: (val: string) => void;
    placeholder?: string;
}

const BulkDeptPicker: React.FC<DeptPickerDropdownProps> = ({
    departments,
    mappedDeptNamesLower,
    value,
    onChange,
    placeholder = 'Select a Department...'
}) => {
    const [open, setOpen] = useState(false);
    const [query, setQuery] = useState('');
    const wrapperRef = useRef<HTMLDivElement>(null);
    const inputRef = useRef<HTMLInputElement>(null);

    useEffect(() => {
        const handleOutside = (e: MouseEvent) => {
            if (wrapperRef.current && !wrapperRef.current.contains(e.target as Node)) {
                setOpen(false);
                setQuery('');
            }
        };
        document.addEventListener('mousedown', handleOutside);
        return () => document.removeEventListener('mousedown', handleOutside);
    }, []);

    useEffect(() => {
        if (open) {
            setTimeout(() => inputRef.current?.focus(), 10);
        }
    }, [open]);

    const sortedDepts = useMemo(() => {
        const inFile: Department[] = [];
        const notInFile: Department[] = [];
        departments.forEach(d => {
            if (mappedDeptNamesLower.has(d.name.trim().toLowerCase())) {
                inFile.push(d);
            } else {
                notInFile.push(d);
            }
        });
        const q = query.trim().toLowerCase();
        const filterFn = (d: Department) => !q || d.name.toLowerCase().includes(q);
        return {
            inFile: inFile.filter(filterFn),
            notInFile: notInFile.filter(filterFn)
        };
    }, [departments, mappedDeptNamesLower, query]);

    const displayLabel = value === '__CLEAR__'
        ? '-- Clear Primary Department --'
        : value || placeholder;

    return (
        <div className="relative" ref={wrapperRef}>
            <button
                type="button"
                onClick={() => setOpen(prev => !prev)}
                className="w-full flex items-center justify-between gap-2 px-3 py-2 text-sm bg-white border border-gray-300 rounded-lg hover:border-gray-400 focus:outline-none focus:ring-2 focus:ring-blue-500 text-left"
            >
                <span className={`truncate ${value ? 'text-gray-900 font-medium' : 'text-gray-400'}`}>
                    {displayLabel}
                </span>
                <ChevronDown className="w-4 h-4 text-gray-400 shrink-0" />
            </button>

            {open && (
                <div className="absolute left-0 right-0 mt-1 z-50 bg-white border border-gray-200 rounded-lg shadow-xl overflow-hidden min-w-[260px]">
                    <div className="p-2 border-b border-gray-100 bg-gray-50">
                        <div className="relative">
                            <Search className="w-3.5 h-3.5 text-gray-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                            <input
                                ref={inputRef}
                                type="text"
                                value={query}
                                onChange={e => setQuery(e.target.value)}
                                placeholder="Search departments..."
                                className="w-full pl-8 pr-2 py-1.5 text-xs bg-white border border-gray-200 rounded focus:outline-none focus:ring-2 focus:ring-blue-500"
                            />
                        </div>
                    </div>
                    <div className="max-h-64 overflow-y-auto py-1 text-sm">
                        {(!query || 'clear primary department'.includes(query.toLowerCase())) && (
                            <button
                                type="button"
                                onClick={() => { onChange('__CLEAR__'); setOpen(false); setQuery(''); }}
                                className={`w-full text-left px-3 py-2 hover:bg-gray-100 flex items-center justify-between text-gray-600 italic ${value === '__CLEAR__' ? 'bg-blue-50 text-blue-700 font-medium' : ''}`}
                            >
                                <span>-- Clear Primary Department --</span>
                                {value === '__CLEAR__' && <Check className="w-4 h-4 text-blue-600 shrink-0" />}
                            </button>
                        )}

                        {sortedDepts.inFile.length > 0 && (
                            <>
                                <div className="px-3 py-1 text-[11px] font-semibold uppercase tracking-wider text-gray-400 bg-gray-50/70">
                                    In Uploaded File
                                </div>
                                {sortedDepts.inFile.map(d => {
                                    const name = d.name.trim();
                                    const isSelected = value.toLowerCase() === name.toLowerCase();
                                    return (
                                        <button
                                            key={d.id}
                                            type="button"
                                            onClick={() => { onChange(name); setOpen(false); setQuery(''); }}
                                            className={`w-full text-left px-3 py-2 hover:bg-blue-50 flex items-center justify-between ${isSelected ? 'bg-blue-50 text-blue-700 font-semibold' : 'text-gray-800'}`}
                                        >
                                            <span className="truncate">{name}</span>
                                            {isSelected && <Check className="w-4 h-4 text-blue-600 shrink-0" />}
                                        </button>
                                    );
                                })}
                            </>
                        )}

                        {sortedDepts.notInFile.length > 0 && (
                            <>
                                <div className="px-3 py-1 text-[11px] font-semibold uppercase tracking-wider text-gray-400 bg-gray-50/70">
                                    Other Planday Departments (Not in File)
                                </div>
                                {sortedDepts.notInFile.map(d => {
                                    const name = d.name.trim();
                                    const isSelected = value.toLowerCase() === name.toLowerCase();
                                    return (
                                        <button
                                            key={d.id}
                                            type="button"
                                            onClick={() => { onChange(name); setOpen(false); setQuery(''); }}
                                            className={`w-full text-left px-3 py-2 hover:bg-blue-50 flex items-center justify-between gap-2 ${isSelected ? 'bg-blue-50 text-blue-700 font-semibold' : 'text-gray-700'}`}
                                        >
                                            <span className="truncate">{name}</span>
                                            <span className="text-[10px] px-1.5 py-0.5 rounded bg-gray-100 text-gray-500 shrink-0">Not in file</span>
                                        </button>
                                    );
                                })}
                            </>
                        )}

                        {sortedDepts.inFile.length === 0 && sortedDepts.notInFile.length === 0 && (
                            <div className="px-3 py-4 text-center text-xs text-gray-400">
                                No matching departments
                            </div>
                        )}
                    </div>
                </div>
            )}
        </div>
    );
};

interface PrimaryDepartmentReviewStepProps {
    rows: any[];
    orderedDeptCols: string[];
    allDepartments: Department[];
    allEmployees: Employee[];
    onComplete: (updatedRows: any[], addedDeptCols: string[]) => void;
    onBack: () => void;
    isLoading?: boolean;
}

type StatusFilter =
    | 'all'
    | 'without_primary'
    | 'with_primary'
    | 'single_no_primary'
    | 'multi_no_primary'
    | 'none_no_primary';

type BulkScope = 'missing_primary' | 'selected' | 'filtered' | 'all';

export const PrimaryDepartmentReviewStep: React.FC<PrimaryDepartmentReviewStepProps> = ({
    rows,
    orderedDeptCols,
    allDepartments,
    allEmployees,
    onComplete,
    onBack,
    isLoading = false
}) => {
    // Analyze initial row states once
    const initialAnalyses = useMemo(() => {
        return rows.map((row, idx) => {
            const analysis = analyzeRowDepartments(row, orderedDeptCols);
            const rowNumber = row.__originalRowNumber__ ?? idx + 2;
            const empName = `${row['First Name'] || ''} ${row['Last Name'] || ''}`.trim() || `Row #${rowNumber}`;
            return {
                rowIndex: idx,
                rowNumber,
                employeeId: Number(row.__importRowId__ ?? (idx + 1)),
                employeeName: empName,
                existingPlandayPrimary: null as string | null,
                ...analysis
            };
        });
    }, [rows, orderedDeptCols]);

    // Track chosen primary department name per rowIndex (null = no primary set)
    const [selectedPrimaryByRow, setSelectedPrimaryByRow] = useState<Record<number, string | null>>(() => {
        const init: Record<number, string | null> = {};
        initialAnalyses.forEach(item => {
            init[item.rowIndex] = item.primaryDeptName;
        });
        return init;
    });

    // Re-sync if rows prop changes
    useEffect(() => {
        const init: Record<number, string | null> = {};
        initialAnalyses.forEach(item => {
            init[item.rowIndex] = item.primaryDeptName;
        });
        setSelectedPrimaryByRow(init);
        setSelectedRowIndices(new Set());
        setCurrentPage(1);
    }, [initialAnalyses]);

    const [selectedRowIndices, setSelectedRowIndices] = useState<Set<number>>(new Set());
    const [searchQuery, setSearchQuery] = useState('');
    const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
    const [primaryDeptFilter, setPrimaryDeptFilter] = useState<string>('ALL');
    const [fileDeptFilter, setFileDeptFilter] = useState<string>('ALL');

    // Bulk apply controls
    const [bulkDeptName, setBulkDeptName] = useState<string>('');
    const [bulkScope, setBulkScope] = useState<BulkScope>('missing_primary');
    const [feedbackBanner, setFeedbackBanner] = useState<string | null>(null);

    // Pagination
    const [currentPage, setCurrentPage] = useState(1);
    const [rowsPerPage, setRowsPerPage] = useState<number | 'ALL'>(50);

    const showFeedback = (msg: string) => {
        setFeedbackBanner(msg);
    };

    useEffect(() => {
        if (!feedbackBanner) return;
        const t = setTimeout(() => setFeedbackBanner(null), 4000);
        return () => clearTimeout(t);
    }, [feedbackBanner]);

    const mappedDeptNamesLower = useMemo(() => {
        const s = new Set<string>();
        orderedDeptCols.forEach(col => s.add(extractDeptNameFromKey(col).toLowerCase()));
        return s;
    }, [orderedDeptCols]);

    const fileDeptOptions = useMemo(() => {
        const names: string[] = [];
        const seen = new Set<string>();
        orderedDeptCols.forEach(col => {
            const name = extractDeptNameFromKey(col);
            const lower = name.toLowerCase();
            if (!seen.has(lower)) {
                seen.add(lower);
                names.push(name);
            }
        });
        return names;
    }, [orderedDeptCols]);

    // Enriched rows combining original analysis with current user selection
    const enrichedRows = useMemo(() => {
        return initialAnalyses.map(item => {
            const currentPrimary = selectedPrimaryByRow[item.rowIndex] ?? null;
            const currentPrimaryLower = currentPrimary ? currentPrimary.toLowerCase() : null;
            const isChanged = (currentPrimaryLower || '') !== (item.primaryDeptName?.toLowerCase() || '');
            const isPrimaryInOriginalRow = currentPrimaryLower
                ? item.assignedDepts.some(d => d.deptName.toLowerCase() === currentPrimaryLower)
                : false;

            return {
                ...item,
                currentPrimary,
                isChanged,
                isPrimaryAddedFromPlanday: !!currentPrimary && !isPrimaryInOriginalRow
            };
        });
    }, [initialAnalyses, selectedPrimaryByRow]);

    // Live summary counts
    const liveStats = useMemo(() => {
        let withPrimary = 0;
        let withoutPrimary = 0;
        let singleDeptNoPrimary = 0;
        let multiDeptNoPrimary = 0;
        let noDeptNoPrimary = 0;
        let singleDeptTotalInFile = 0;
        let multiDeptTotalInFile = 0;
        let hasAnyChanges = false;
        let withDeptAndNoPrimary = 0;

        enrichedRows.forEach(r => {
            if (r.isChanged) hasAnyChanges = true;
            if (r.assignedDepts.length === 1) singleDeptTotalInFile++;
            if (r.assignedDepts.length > 1) multiDeptTotalInFile++;

            if (r.currentPrimary) {
                withPrimary++;
            } else {
                withoutPrimary++;
                if (r.assignedDepts.length === 1) {
                    singleDeptNoPrimary++;
                    withDeptAndNoPrimary++;
                } else if (r.assignedDepts.length > 1) {
                    multiDeptNoPrimary++;
                    withDeptAndNoPrimary++;
                } else {
                    noDeptNoPrimary++;
                }
            }
        });

        return {
            total: enrichedRows.length,
            withPrimary,
            withoutPrimary,
            singleDeptNoPrimary,
            multiDeptNoPrimary,
            noDeptNoPrimary,
            singleDeptTotalInFile,
            multiDeptTotalInFile,
            withDeptAndNoPrimary,
            hasAnyChanges
        };
    }, [enrichedRows]);

    // Distinct currently-set primary departments for the Primary Dept filter dropdown
    const activePrimaryDeptOptions = useMemo(() => {
        const counts = new Map<string, { label: string; count: number }>();
        enrichedRows.forEach(r => {
            if (r.currentPrimary) {
                const lower = r.currentPrimary.toLowerCase();
                const existing = counts.get(lower);
                if (existing) {
                    existing.count++;
                } else {
                    counts.set(lower, { label: r.currentPrimary, count: 1 });
                }
            }
        });
        return Array.from(counts.values()).sort((a, b) => a.label.localeCompare(b.label));
    }, [enrichedRows]);

    // Filtered rows
    const filteredRows = useMemo(() => {
        const q = searchQuery.trim().toLowerCase();
        return enrichedRows.filter(r => {
            if (q) {
                const matchesName = r.employeeName.toLowerCase().includes(q);
                const matchesRow = String(r.rowNumber).includes(q);
                const matchesDept =
                    (r.currentPrimary && r.currentPrimary.toLowerCase().includes(q)) ||
                    r.assignedDepts.some(d => d.deptName.toLowerCase().includes(q));
                if (!matchesName && !matchesRow && !matchesDept) return false;
            }

            if (statusFilter === 'without_primary' && r.currentPrimary) return false;
            if (statusFilter === 'with_primary' && !r.currentPrimary) return false;
            if (statusFilter === 'single_no_primary' && (r.currentPrimary || r.assignedDepts.length !== 1)) return false;
            if (statusFilter === 'multi_no_primary' && (r.currentPrimary || r.assignedDepts.length <= 1)) return false;
            if (statusFilter === 'none_no_primary' && (r.currentPrimary || r.assignedDepts.length !== 0)) return false;

            if (primaryDeptFilter === 'NONE') {
                if (r.currentPrimary) return false;
            } else if (primaryDeptFilter !== 'ALL') {
                if (!r.currentPrimary || r.currentPrimary.toLowerCase() !== primaryDeptFilter.toLowerCase()) return false;
            }

            if (fileDeptFilter !== 'ALL') {
                const hasInFile = r.assignedDepts.some(d => d.deptName.toLowerCase() === fileDeptFilter.toLowerCase());
                if (!hasInFile) return false;
            }

            return true;
        });
    }, [enrichedRows, searchQuery, statusFilter, primaryDeptFilter, fileDeptFilter]);

    // Reset page when filters change
    useEffect(() => {
        setCurrentPage(1);
    }, [searchQuery, statusFilter, primaryDeptFilter, fileDeptFilter, rowsPerPage]);

    const totalPages = rowsPerPage === 'ALL' ? 1 : Math.max(1, Math.ceil(filteredRows.length / rowsPerPage));
    const paginatedRows = useMemo(() => {
        if (rowsPerPage === 'ALL') return filteredRows;
        const start = (currentPage - 1) * rowsPerPage;
        return filteredRows.slice(start, start + rowsPerPage);
    }, [filteredRows, currentPage, rowsPerPage]);

    // Selection helpers
    const allFilteredSelected = filteredRows.length > 0 && filteredRows.every(r => selectedRowIndices.has(r.rowIndex));

    const toggleSelectAllFiltered = () => {
        const next = new Set(selectedRowIndices);
        if (allFilteredSelected) {
            filteredRows.forEach(r => next.delete(r.rowIndex));
            if (next.size === 0 && bulkScope === 'selected') {
                setBulkScope('missing_primary');
            }
        } else {
            filteredRows.forEach(r => next.add(r.rowIndex));
            if (next.size > 0) setBulkScope('selected');
        }
        setSelectedRowIndices(next);
    };

    const toggleRowSelection = (rowIndex: number) => {
        const next = new Set(selectedRowIndices);
        if (next.has(rowIndex)) {
            next.delete(rowIndex);
            if (next.size === 0 && bulkScope === 'selected') {
                setBulkScope('missing_primary');
            }
        } else {
            next.add(rowIndex);
            setBulkScope('selected');
        }
        setSelectedRowIndices(next);
    };

    // Row primary update
    const setRowPrimary = (rowIndex: number, deptName: string | null) => {
        setSelectedPrimaryByRow(prev => ({
            ...prev,
            [rowIndex]: deptName
        }));
    };

    // Quick Action 1: Set all single Department selections as the Primary Department
    const handleSetAllSingleDeptsAsPrimary = () => {
        let count = 0;
        setSelectedPrimaryByRow(prev => {
            const next = { ...prev };
            initialAnalyses.forEach(item => {
                if (!next[item.rowIndex] && item.assignedDepts.length === 1) {
                    next[item.rowIndex] = item.assignedDepts[0].deptName;
                    count++;
                }
            });
            return next;
        });
        if (count > 0) {
            showFeedback(`Set Primary Department for ${count} single-department employee${count === 1 ? '' : 's'}.`);
        }
    };

    // Quick Action 2: Set the first department in the row as Primary
    const firstDeptActionTargets = useMemo(() => {
        if (selectedRowIndices.size > 0) {
            return enrichedRows.filter(r => selectedRowIndices.has(r.rowIndex) && r.assignedDepts.length > 0);
        }
        return enrichedRows.filter(r => !r.currentPrimary && r.assignedDepts.length > 0);
    }, [enrichedRows, selectedRowIndices]);

    const handleSetFirstDeptInRowAsPrimary = () => {
        if (firstDeptActionTargets.length === 0) return;
        let count = 0;
        setSelectedPrimaryByRow(prev => {
            const next = { ...prev };
            firstDeptActionTargets.forEach(item => {
                if (item.assignedDepts.length > 0) {
                    const firstDept = item.assignedDepts[0].deptName;
                    if ((next[item.rowIndex] || '').toLowerCase() !== firstDept.toLowerCase()) {
                        next[item.rowIndex] = firstDept;
                        count++;
                    }
                }
            });
            return next;
        });
        if (count > 0) {
            showFeedback(`Set the 1st department in each row as Primary for ${count} employee${count === 1 ? '' : 's'}.`);
        }
    };

    // Quick Action 3: Bulk Apply a Department of choice
    const bulkTargetRowIndices = useMemo(() => {
        if (bulkScope === 'selected') {
            return Array.from(selectedRowIndices);
        }
        if (bulkScope === 'missing_primary') {
            return enrichedRows.filter(r => !r.currentPrimary).map(r => r.rowIndex);
        }
        if (bulkScope === 'filtered') {
            return filteredRows.map(r => r.rowIndex);
        }
        return enrichedRows.map(r => r.rowIndex);
    }, [bulkScope, selectedRowIndices, enrichedRows, filteredRows]);

    const handleBulkApply = () => {
        if (!bulkDeptName || bulkTargetRowIndices.length === 0) return;
        const targetVal = bulkDeptName === '__CLEAR__' ? null : bulkDeptName;
        setSelectedPrimaryByRow(prev => {
            const next = { ...prev };
            bulkTargetRowIndices.forEach(idx => {
                next[idx] = targetVal;
            });
            return next;
        });
        const label = targetVal ? `"${targetVal}"` : 'Cleared Primary Department';
        showFeedback(
            targetVal
                ? `Applied ${label} as Primary Department to ${bulkTargetRowIndices.length} employee${bulkTargetRowIndices.length === 1 ? '' : 's'}.`
                : `Cleared Primary Department for ${bulkTargetRowIndices.length} employee${bulkTargetRowIndices.length === 1 ? '' : 's'}.`
        );
    };

    const handleResetChanges = () => {
        const init: Record<number, string | null> = {};
        initialAnalyses.forEach(item => {
            init[item.rowIndex] = item.primaryDeptName;
        });
        setSelectedPrimaryByRow(init);
        showFeedback('Reverted all Primary Department changes back to the uploaded file.');
    };

    const handleConfirmAndContinue = () => {
        const addedColsSet = new Set<string>();

        const updatedRows = rows.map((originalRow, idx) => {
            const newRow = { ...originalRow };
            const chosenPrimary = selectedPrimaryByRow[idx] ?? null;
            const chosenLower = chosenPrimary ? chosenPrimary.toLowerCase() : null;

            // Find all existing department keys on this row + orderedDeptCols
            const existingDeptKeys = new Map<string, string>(); // lowerDeptName -> exact key
            orderedDeptCols.forEach(k => {
                if (isDeptColumnKey(k)) {
                    existingDeptKeys.set(extractDeptNameFromKey(k).toLowerCase(), k);
                }
            });
            Object.keys(newRow).forEach(k => {
                if (isDeptColumnKey(k)) {
                    const lowerName = extractDeptNameFromKey(k).toLowerCase();
                    if (!existingDeptKeys.has(lowerName)) {
                        existingDeptKeys.set(lowerName, k);
                    }
                }
            });

            // Downgrade any existing 'xx' that is NOT the chosen primary back to 'x'
            Object.keys(newRow).forEach(k => {
                if (isDeptColumnKey(k)) {
                    const val = String(newRow[k] || '').trim().toLowerCase();
                    if (val === 'xx') {
                        const deptNameLower = extractDeptNameFromKey(k).toLowerCase();
                        if (!chosenLower || deptNameLower !== chosenLower) {
                            newRow[k] = 'x';
                        }
                    }
                }
            });

            // Apply chosen primary department ('xx')
            if (chosenPrimary && chosenLower) {
                const matchedKey = existingDeptKeys.get(chosenLower);
                if (matchedKey) {
                    newRow[matchedKey] = 'xx';
                } else {
                    const canonicalDept = allDepartments.find(
                        d => d.name.trim().toLowerCase() === chosenLower
                    );
                    const finalDeptName = canonicalDept ? canonicalDept.name.trim() : chosenPrimary.trim();
                    const newKey = `${DEPT_KEY_PREFIX}${finalDeptName}`;
                    newRow[newKey] = 'xx';
                    addedColsSet.add(newKey);
                }
            }

            return newRow;
        });

        onComplete(updatedRows, Array.from(addedColsSet));
    };

    const hasActiveFilters =
        searchQuery.trim() !== '' ||
        statusFilter !== 'all' ||
        primaryDeptFilter !== 'ALL' ||
        fileDeptFilter !== 'ALL';

    const clearFilters = () => {
        setSearchQuery('');
        setStatusFilter('all');
        setPrimaryDeptFilter('ALL');
        setFileDeptFilter('ALL');
    };

    return (
        <div className="bg-white p-6 sm:p-8 rounded-xl shadow-lg border border-gray-100">
            {/* Header */}
            <div className="flex flex-col md:flex-row md:items-start md:justify-between gap-4 mb-6">
                <div className="flex items-start gap-3">
                    <div className="bg-blue-100 p-2.5 rounded-xl text-blue-600 shrink-0 mt-0.5">
                        <Building2 className="w-6 h-6" />
                    </div>
                    <div>
                        <h2 className="text-2xl font-bold text-gray-900">Review Primary Departments</h2>
                        <p className="text-sm text-gray-500 mt-1">
                            Review and assign each employee&apos;s Primary Department (<code className="px-1 py-0.5 bg-gray-100 rounded text-gray-700 font-mono text-xs">xx</code>) before continuing to the review table. Click any department badge, select per row, or use quick/bulk actions below.
                        </p>
                    </div>
                </div>
                {liveStats.hasAnyChanges && (
                    <button
                        type="button"
                        onClick={handleResetChanges}
                        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-gray-600 bg-white border border-gray-300 rounded-lg hover:bg-gray-50 transition-colors shrink-0 self-start"
                    >
                        <RotateCcw className="w-3.5 h-3.5" />
                        Reset Changes
                    </button>
                )}
            </div>

            {/* Summary KPI Cards */}
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-6">
                <button
                    type="button"
                    onClick={() => setStatusFilter('all')}
                    className={`p-3.5 rounded-lg border text-left transition-all ${statusFilter === 'all' ? 'border-blue-500 bg-blue-50/60 ring-1 ring-blue-500' : 'border-gray-200 bg-gray-50/50 hover:bg-gray-50'}`}
                >
                    <div className="text-xs font-medium text-gray-500">All Employees in File</div>
                    <div className="text-2xl font-bold text-gray-900 mt-0.5">{liveStats.total}</div>
                </button>

                <button
                    type="button"
                    onClick={() => setStatusFilter(statusFilter === 'with_primary' ? 'all' : 'with_primary')}
                    className={`p-3.5 rounded-lg border text-left transition-all ${statusFilter === 'with_primary' ? 'border-emerald-500 bg-emerald-50/70 ring-1 ring-emerald-500' : 'border-gray-200 bg-gray-50/50 hover:bg-gray-50'}`}
                >
                    <div className="text-xs font-medium text-emerald-700">Primary Dept Set (xx)</div>
                    <div className="text-2xl font-bold text-emerald-700 mt-0.5">{liveStats.withPrimary}</div>
                </button>

                <button
                    type="button"
                    onClick={() => setStatusFilter(statusFilter === 'without_primary' ? 'all' : 'without_primary')}
                    className={`p-3.5 rounded-lg border text-left transition-all ${statusFilter === 'without_primary' ? 'border-amber-500 bg-amber-50/70 ring-1 ring-amber-500' : 'border-gray-200 bg-gray-50/50 hover:bg-gray-50'}`}
                >
                    <div className="text-xs font-medium text-amber-700">Without Primary Dept</div>
                    <div className="text-2xl font-bold text-amber-700 mt-0.5">{liveStats.withoutPrimary}</div>
                </button>

                <div className="p-3.5 rounded-lg border border-gray-200 bg-gray-50/50 flex flex-col justify-center gap-1 text-xs text-gray-600">
                    <div className="flex items-center justify-between">
                        <span>1 dept (no primary):</span>
                        <button
                            type="button"
                            onClick={() => setStatusFilter('single_no_primary')}
                            className="font-bold text-blue-700 hover:underline"
                        >
                            {liveStats.singleDeptNoPrimary}
                        </button>
                    </div>
                    <div className="flex items-center justify-between">
                        <span>Multiple depts (no primary):</span>
                        <button
                            type="button"
                            onClick={() => setStatusFilter('multi_no_primary')}
                            className="font-bold text-amber-700 hover:underline"
                        >
                            {liveStats.multiDeptNoPrimary}
                        </button>
                    </div>
                    <div className="flex items-center justify-between">
                        <span>0 depts in file (no primary):</span>
                        <button
                            type="button"
                            onClick={() => setStatusFilter('none_no_primary')}
                            className="font-bold text-gray-700 hover:underline"
                        >
                            {liveStats.noDeptNoPrimary}
                        </button>
                    </div>
                </div>
            </div>

            {/* Quick Actions & Bulk Apply Panel */}
            <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 mb-5 space-y-4">
                {/* Row 1: One-click Smart Actions */}
                <div className="flex flex-wrap items-center gap-3">
                    <span className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1.5 mr-1">
                        <Sparkles className="w-3.5 h-3.5 text-blue-600" />
                        Quick Actions
                    </span>

                    {liveStats.singleDeptTotalInFile > 0 && (
                        <button
                            type="button"
                            onClick={handleSetAllSingleDeptsAsPrimary}
                            disabled={liveStats.singleDeptNoPrimary === 0}
                            className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-lg text-sm font-semibold transition-colors shadow-sm ${
                                liveStats.singleDeptNoPrimary > 0
                                    ? 'bg-blue-600 text-white hover:bg-blue-700'
                                    : 'bg-emerald-50 text-emerald-700 border border-emerald-200 cursor-default shadow-none'
                            }`}
                        >
                            {liveStats.singleDeptNoPrimary > 0 ? (
                                <>
                                    <Star className="w-4 h-4" />
                                    <span>Set all single Department selections as the Primary Department</span>
                                    <span className="px-1.5 py-0.5 text-xs rounded-full bg-white/20 font-bold">
                                        {liveStats.singleDeptNoPrimary}
                                    </span>
                                </>
                            ) : (
                                <>
                                    <CheckCircle2 className="w-4 h-4" />
                                    <span>All single Department selections set as Primary</span>
                                </>
                            )}
                        </button>
                    )}

                    <button
                        type="button"
                        onClick={handleSetFirstDeptInRowAsPrimary}
                        disabled={firstDeptActionTargets.length === 0}
                        className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg text-sm font-semibold bg-white border border-slate-300 text-slate-800 hover:bg-slate-100 disabled:opacity-45 disabled:cursor-not-allowed transition-colors"
                        title="Sets the first department column marked with 'x' in each employee's row as their Primary Department (xx)"
                    >
                        <Layers className="w-4 h-4 text-indigo-600" />
                        <span>
                            {selectedRowIndices.size > 0
                                ? `Set 1st department in row as Primary (${firstDeptActionTargets.length} selected)`
                                : `Set 1st department in row as Primary (${firstDeptActionTargets.length})`}
                        </span>
                    </button>
                </div>

                {/* Row 2: Bulk Apply Department of Choice */}
                <div className="pt-3 border-t border-slate-200/80 flex flex-col lg:flex-row lg:items-center gap-3">
                    <div className="text-xs font-bold uppercase tracking-wider text-slate-500 shrink-0">
                        Bulk Apply Department
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5 flex-1">
                        <div className="sm:col-span-5">
                            <BulkDeptPicker
                                departments={allDepartments}
                                mappedDeptNamesLower={mappedDeptNamesLower}
                                value={bulkDeptName}
                                onChange={setBulkDeptName}
                                placeholder="Choose any Planday Department..."
                            />
                        </div>
                        <div className="sm:col-span-5">
                            <select
                                value={bulkScope}
                                onChange={e => setBulkScope(e.target.value as BulkScope)}
                                className="w-full px-3 py-2 text-sm bg-white border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500 text-gray-800"
                            >
                                <option value="missing_primary">
                                    Apply to all rows without Primary ({liveStats.withoutPrimary})
                                </option>
                                <option value="selected">
                                    Apply to checked/selected rows ({selectedRowIndices.size})
                                </option>
                                <option value="filtered">
                                    Apply to currently filtered rows ({filteredRows.length})
                                </option>
                                <option value="all">
                                    Apply to all employees in file ({liveStats.total})
                                </option>
                            </select>
                        </div>
                        <div className="sm:col-span-2">
                            <button
                                type="button"
                                onClick={handleBulkApply}
                                disabled={!bulkDeptName || bulkTargetRowIndices.length === 0}
                                className="w-full px-4 py-2 rounded-lg bg-slate-800 text-white text-sm font-semibold hover:bg-slate-900 disabled:opacity-40 disabled:cursor-not-allowed transition-colors"
                            >
                                Apply
                            </button>
                        </div>
                    </div>
                </div>
                <p className="text-xs text-slate-500">
                    Tip: You can bulk apply any Planday department—even if that department column was not included or mapped for the employee in your uploaded file.
                </p>
            </div>

            {feedbackBanner && (
                <div className="mb-4 px-4 py-2.5 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-sm font-medium flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                        <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                        <span>{feedbackBanner}</span>
                    </div>
                    <button type="button" onClick={() => setFeedbackBanner(null)} className="text-emerald-600 hover:text-emerald-800">
                        <X className="w-4 h-4" />
                    </button>
                </div>
            )}

            {/* Filters Bar */}
            <div className="flex flex-col lg:flex-row lg:items-center gap-3 mb-4">
                <div className="relative flex-1 min-w-[200px]">
                    <Search className="w-4 h-4 text-gray-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                        type="text"
                        value={searchQuery}
                        onChange={e => setSearchQuery(e.target.value)}
                        placeholder="Search employee name, row #, or department..."
                        className="w-full pl-9 pr-3 py-2 text-sm border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500 bg-white"
                    />
                </div>

                <div className="flex flex-wrap items-center gap-2">
                    <div className="flex items-center gap-1.5 text-xs font-medium text-gray-500">
                        <Filter className="w-3.5 h-3.5" />
                        <span>Filters:</span>
                    </div>

                    <select
                        value={statusFilter}
                        onChange={e => setStatusFilter(e.target.value as StatusFilter)}
                        className="px-3 py-2 text-sm border border-gray-300 rounded-lg bg-white text-gray-700 focus:outline-none focus:ring-2 focus:ring-blue-500"
                        aria-label="Filter by primary department status"
                    >
                        <option value="all">Status: All Employees ({liveStats.total})</option>
                        <option value="without_primary">Without Primary Dept ({liveStats.withoutPrimary})</option>
                        <option value="with_primary">With Primary Dept ({liveStats.withPrimary})</option>
                        <option value="single_no_primary">1 Dept in File, No Primary ({liveStats.singleDeptNoPrimary})</option>
                        <option value="multi_no_primary">Multiple Depts, No Primary ({liveStats.multiDeptNoPrimary})</option>
                        <option value="none_no_primary">0 Depts in File, No Primary ({liveStats.noDeptNoPrimary})</option>
                    </select>

                    <select
                        value={primaryDeptFilter}
                        onChange={e => setPrimaryDeptFilter(e.target.value)}
                        className="px-3 py-2 text-sm border border-gray-300 rounded-lg bg-white text-gray-700 focus:outline-none focus:ring-2 focus:ring-blue-500 max-w-[220px]"
                        aria-label="Filter by assigned primary department"
                    >
                        <option value="ALL">Primary Dept: Any</option>
                        <option value="NONE">Primary Dept: Not Set ({liveStats.withoutPrimary})</option>
                        {activePrimaryDeptOptions.map(opt => (
                            <option key={opt.label} value={opt.label}>
                                Primary: {opt.label} ({opt.count})
                            </option>
                        ))}
                    </select>

                    {fileDeptOptions.length > 0 && (
                        <select
                            value={fileDeptFilter}
                            onChange={e => setFileDeptFilter(e.target.value)}
                            className="px-3 py-2 text-sm border border-gray-300 rounded-lg bg-white text-gray-700 focus:outline-none focus:ring-2 focus:ring-blue-500 max-w-[210px]"
                            aria-label="Filter by department in file"
                        >
                            <option value="ALL">In Row: Any Dept</option>
                            {fileDeptOptions.map(name => (
                                <option key={name} value={name}>
                                    In Row: {name}
                                </option>
                            ))}
                        </select>
                    )}

                    {hasActiveFilters && (
                        <button
                            type="button"
                            onClick={clearFilters}
                            className="px-2.5 py-2 text-xs font-semibold text-blue-600 hover:text-blue-800 hover:bg-blue-50 rounded-lg transition-colors"
                        >
                            Clear filters
                        </button>
                    )}
                </div>
            </div>

            {/* Selection info strip */}
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-gray-500 mb-2">
                <div className="flex items-center gap-3">
                    <span>
                        Showing <strong>{filteredRows.length}</strong> of <strong>{liveStats.total}</strong> employee{liveStats.total === 1 ? '' : 's'}
                    </span>
                    {selectedRowIndices.size > 0 && (
                        <span className="inline-flex items-center gap-1.5 text-blue-700 font-semibold">
                            • {selectedRowIndices.size} selected
                            <button
                                type="button"
                                onClick={() => {
                                    setSelectedRowIndices(new Set());
                                    if (bulkScope === 'selected') setBulkScope('missing_primary');
                                }}
                                className="underline hover:text-blue-900 font-normal"
                            >
                                Clear selection
                            </button>
                        </span>
                    )}
                </div>
                <div className="flex items-center gap-2">
                    <span>Rows per page:</span>
                    <select
                        value={rowsPerPage}
                        onChange={e => setRowsPerPage(e.target.value === 'ALL' ? 'ALL' : Number(e.target.value))}
                        className="border border-gray-300 rounded px-2 py-0.5 text-xs bg-white text-gray-700"
                    >
                        <option value={50}>50</option>
                        <option value={100}>100</option>
                        <option value={250}>250</option>
                        <option value="ALL">All</option>
                    </select>
                </div>
            </div>

            {/* Employees Table */}
            <div className="border border-gray-200 rounded-xl overflow-hidden mb-5">
                <div className="max-h-[520px] overflow-auto">
                    <table className="w-full text-left text-sm border-collapse">
                        <thead className="bg-gray-50 sticky top-0 z-10 border-b border-gray-200">
                            <tr>
                                <th className="p-3 w-10 text-center">
                                    <input
                                        type="checkbox"
                                        checked={allFilteredSelected}
                                        onChange={toggleSelectAllFiltered}
                                        className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer"
                                        title="Select/deselect all filtered rows"
                                    />
                                </th>
                                <th className="p-3 font-semibold text-gray-700 w-16">Row</th>
                                <th className="p-3 font-semibold text-gray-700 min-w-[180px]">Employee</th>
                                <th className="p-3 font-semibold text-gray-700 min-w-[240px]">Departments in File</th>
                                <th className="p-3 font-semibold text-gray-700 w-40">Primary Status</th>
                                <th className="p-3 font-semibold text-gray-700 min-w-[260px]">Primary Department (xx)</th>
                            </tr>
                        </thead>
                        <tbody className="divide-y divide-gray-100">
                            {paginatedRows.length === 0 ? (
                                <tr>
                                    <td colSpan={6} className="p-10 text-center text-gray-500">
                                        No employees match the current filters.
                                    </td>
                                </tr>
                            ) : (
                                paginatedRows.map(item => {
                                    const isChecked = selectedRowIndices.has(item.rowIndex);
                                    const firstDeptName = item.assignedDepts.length > 0 ? item.assignedDepts[0].deptName : null;
                                    const showInlineUseFirst =
                                        item.assignedDepts.length > 1 &&
                                        firstDeptName &&
                                        (!item.currentPrimary || item.currentPrimary.toLowerCase() !== firstDeptName.toLowerCase());

                                    // Compute "Other Planday Departments" not in item.assignedDepts
                                    const assignedLowerSet = new Set(item.assignedDepts.map(d => d.deptName.toLowerCase()));
                                    const otherPlandayDepts = allDepartments.filter(
                                        d => !assignedLowerSet.has(d.name.trim().toLowerCase())
                                    );

                                    return (
                                        <tr
                                            key={item.rowIndex}
                                            className={`transition-colors ${
                                                isChecked
                                                    ? 'bg-blue-50/50'
                                                    : !item.currentPrimary
                                                        ? 'bg-amber-50/25 hover:bg-amber-50/50'
                                                        : 'hover:bg-gray-50'
                                            }`}
                                        >
                                            <td className="p-3 text-center align-middle">
                                                <input
                                                    type="checkbox"
                                                    checked={isChecked}
                                                    onChange={() => toggleRowSelection(item.rowIndex)}
                                                    className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer"
                                                />
                                            </td>
                                            <td className="p-3 text-gray-500 font-mono text-xs align-middle">
                                                #{item.rowNumber}
                                            </td>
                                            <td className="p-3 align-middle">
                                                <div className="font-medium text-gray-900" dir="auto">
                                                    {item.employeeName}
                                                </div>
                                                {item.existingPlandayPrimary && (
                                                    <div className="text-xs text-gray-400 mt-0.5">
                                                        Current in Planday: <span className="text-gray-600">{item.existingPlandayPrimary}</span>
                                                    </div>
                                                )}
                                            </td>
                                            <td className="p-3 align-middle">
                                                <div className="flex flex-wrap gap-1.5 items-center">
                                                    {item.assignedDepts.map((dept, dIdx) => {
                                                        const isSelectedPrimary =
                                                            !!item.currentPrimary &&
                                                            item.currentPrimary.toLowerCase() === dept.deptName.toLowerCase();
                                                        return (
                                                            <button
                                                                key={dept.colKey}
                                                                type="button"
                                                                onClick={() =>
                                                                    setRowPrimary(
                                                                        item.rowIndex,
                                                                        isSelectedPrimary ? null : dept.deptName
                                                                    )
                                                                }
                                                                title={
                                                                    isSelectedPrimary
                                                                        ? 'Click to unset as Primary (will remain "x")'
                                                                        : `Click to set "${dept.deptName}" as Primary Department (xx)`
                                                                }
                                                                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs font-medium border transition-all cursor-pointer ${
                                                                    isSelectedPrimary
                                                                        ? 'bg-blue-600 text-white border-blue-600 shadow-xs'
                                                                        : 'bg-white text-gray-700 border-gray-300 hover:border-blue-400 hover:text-blue-700'
                                                                }`}
                                                            >
                                                                {isSelectedPrimary && <Star className="w-3 h-3 fill-current shrink-0" />}
                                                                <span>{dept.deptName}</span>
                                                                <span className={`font-mono text-[10px] ${isSelectedPrimary ? 'text-blue-100' : 'text-gray-400'}`}>
                                                                    {isSelectedPrimary ? 'xx' : 'x'}
                                                                </span>
                                                                {dIdx === 0 && item.assignedDepts.length > 1 && (
                                                                    <span className={`text-[10px] px-1 rounded ${isSelectedPrimary ? 'bg-blue-500 text-white' : 'bg-gray-100 text-gray-500'}`}>
                                                                        1st
                                                                    </span>
                                                                )}
                                                            </button>
                                                        );
                                                    })}

                                                    {item.isPrimaryAddedFromPlanday && item.currentPrimary && (
                                                        <button
                                                            type="button"
                                                            onClick={() => setRowPrimary(item.rowIndex, null)}
                                                            title="Added via Primary Department selection (not originally mapped in this row). Click to remove."
                                                            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs font-medium bg-indigo-600 text-white border border-indigo-600 shadow-xs"
                                                        >
                                                            <Star className="w-3 h-3 fill-current shrink-0" />
                                                            <span>{item.currentPrimary}</span>
                                                            <span className="font-mono text-[10px] text-indigo-100">xx</span>
                                                            <span className="text-[10px] px-1 rounded bg-indigo-500 text-white">added</span>
                                                        </button>
                                                    )}

                                                    {item.assignedDepts.length === 0 && !item.isPrimaryAddedFromPlanday && (
                                                        <span className="text-xs text-gray-400 italic">
                                                            No departments set in row
                                                        </span>
                                                    )}

                                                    {item.removedDepts.map(rem => (
                                                        <span
                                                            key={rem.colKey}
                                                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] bg-red-50 text-red-600 border border-red-200 line-through"
                                                            title={`Marked REMOVE in uploaded file`}
                                                        >
                                                            {rem.deptName}
                                                        </span>
                                                    ))}
                                                </div>
                                            </td>
                                            <td className="p-3 align-middle">
                                                {item.currentPrimary ? (
                                                    <div className="flex flex-col items-start gap-0.5">
                                                        <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold bg-emerald-100 text-emerald-800">
                                                            <CheckCircle2 className="w-3.5 h-3.5" />
                                                            Primary Set
                                                        </span>
                                                        {item.isChanged && (
                                                            <span className="text-[11px] text-blue-600 font-medium">Modified</span>
                                                        )}
                                                    </div>
                                                ) : (
                                                    <div className="flex flex-col items-start gap-0.5">
                                                        <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold bg-amber-100 text-amber-800">
                                                            <AlertTriangle className="w-3.5 h-3.5" />
                                                            No Primary
                                                        </span>
                                                        <span className="text-[11px] text-gray-500">
                                                            {item.assignedDepts.length === 1
                                                                ? '1 dept in row'
                                                                : item.assignedDepts.length > 1
                                                                    ? `${item.assignedDepts.length} depts in row`
                                                                    : '0 depts in row'}
                                                        </span>
                                                    </div>
                                                )}
                                            </td>
                                            <td className="p-3 align-middle">
                                                <div className="flex items-center gap-2">
                                                    <select
                                                        value={item.currentPrimary || ''}
                                                        onChange={e => setRowPrimary(item.rowIndex, e.target.value || null)}
                                                        className={`flex-1 min-w-0 px-2.5 py-1.5 text-sm rounded-lg border bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                                                            item.currentPrimary
                                                                ? 'border-gray-300 text-gray-900 font-medium'
                                                                : 'border-amber-300 text-gray-600'
                                                        }`}
                                                    >
                                                        <option value="">-- No Primary Department --</option>
                                                        {item.assignedDepts.length > 0 && (
                                                            <optgroup label="Departments in this row">
                                                                {item.assignedDepts.map((d, dIdx) => (
                                                                    <option key={d.colKey} value={d.deptName}>
                                                                        {d.deptName}{dIdx === 0 && item.assignedDepts.length > 1 ? ' (1st in row)' : ''}
                                                                    </option>
                                                                ))}
                                                            </optgroup>
                                                        )}
                                                        {otherPlandayDepts.length > 0 && (
                                                            <optgroup label="Other Planday Departments (adds dept to row)">
                                                                {otherPlandayDepts.map(d => (
                                                                    <option key={d.id} value={d.name.trim()}>
                                                                        {d.name.trim()}
                                                                    </option>
                                                                ))}
                                                            </optgroup>
                                                        )}
                                                    </select>

                                                    {showInlineUseFirst && firstDeptName && (
                                                        <button
                                                            type="button"
                                                            onClick={() => setRowPrimary(item.rowIndex, firstDeptName)}
                                                            title={`Set "${firstDeptName}" (1st department in row) as Primary`}
                                                            className="px-2.5 py-1.5 text-xs font-semibold rounded-lg border border-indigo-200 bg-indigo-50 text-indigo-700 hover:bg-indigo-100 transition-colors shrink-0 whitespace-nowrap"
                                                        >
                                                            Use 1st
                                                        </button>
                                                    )}
                                                </div>
                                            </td>
                                        </tr>
                                    );
                                })
                            )}
                        </tbody>
                    </table>
                </div>
            </div>

            {/* Pagination */}
            {rowsPerPage !== 'ALL' && totalPages > 1 && (
                <div className="flex items-center justify-between mb-6 text-sm">
                    <span className="text-gray-500">
                        Page <strong>{currentPage}</strong> of <strong>{totalPages}</strong>
                    </span>
                    <div className="flex items-center gap-2">
                        <button
                            type="button"
                            disabled={currentPage <= 1}
                            onClick={() => setCurrentPage(p => Math.max(1, p - 1))}
                            className="px-3 py-1.5 rounded-lg border border-gray-300 bg-white text-gray-700 hover:bg-gray-50 disabled:opacity-40"
                        >
                            Previous
                        </button>
                        <button
                            type="button"
                            disabled={currentPage >= totalPages}
                            onClick={() => setCurrentPage(p => Math.min(totalPages, p + 1))}
                            className="px-3 py-1.5 rounded-lg border border-gray-300 bg-white text-gray-700 hover:bg-gray-50 disabled:opacity-40"
                        >
                            Next
                        </button>
                    </div>
                </div>
            )}

            {/* Footer Actions */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 pt-4 border-t border-gray-100">
                <button
                    type="button"
                    onClick={onBack}
                    disabled={isLoading}
                    className="inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-lg border border-gray-300 bg-white text-gray-700 font-semibold hover:bg-gray-50 transition-colors"
                >
                    <ArrowLeft className="w-4 h-4" />
                    Back to Field Mapping
                </button>

                <div className="flex flex-col sm:flex-row sm:items-center gap-3">
                    <span className="text-xs text-gray-500 text-right">
                        <strong>{liveStats.withPrimary}</strong> of <strong>{liveStats.total}</strong> with Primary Dept set
                        {liveStats.withoutPrimary > 0 ? ` (${liveStats.withoutPrimary} without Primary will be imported without a Primary Department)` : ''}
                    </span>
                    <button
                        type="button"
                        onClick={handleConfirmAndContinue}
                        disabled={isLoading}
                        className="inline-flex items-center justify-center gap-2 px-6 py-2.5 rounded-lg bg-blue-600 text-white font-bold hover:bg-blue-700 disabled:opacity-50 transition-colors shadow-sm"
                    >
                        <span>Continue to Review</span>
                        <ArrowRight className="w-4 h-4" />
                    </button>
                </div>
            </div>
        </div>
    );
};
