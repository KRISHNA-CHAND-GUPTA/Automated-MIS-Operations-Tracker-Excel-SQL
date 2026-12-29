-- ============================================================================
-- AUTOMATED MIS & OPERATIONS TRACKER (SQL QUERIES)
-- ============================================================================

-- 1. Daily Branch-Wise Operations & SLA Compliance Summary
SELECT 
    branch_location,
    report_date,
    COUNT(ticket_id) AS total_tasks,
    SUM(CASE WHEN completion_status = 'Completed' AND turnaround_hours <= sla_limit THEN 1 ELSE 0 END) AS within_sla,
    SUM(CASE WHEN turnaround_hours > sla_limit THEN 1 ELSE 0 END) AS sla_breached,
    ROUND((SUM(CASE WHEN turnaround_hours <= sla_limit THEN 1 ELSE 0 END) / COUNT(ticket_id)) * 100, 2) AS sla_compliance_pct
FROM operations_log
GROUP BY branch_location, report_date
ORDER BY report_date DESC, sla_compliance_pct ASC;

-- 2. Monthly Department Resource Utilization & Budget Variance
SELECT 
    department,
    DATE_FORMAT(transaction_date, '%Y-%m') AS billing_month,
    ROUND(SUM(allocated_budget), 2) AS total_budget,
    ROUND(SUM(actual_spend), 2) AS actual_expense,
    ROUND(SUM(allocated_budget) - SUM(actual_spend), 2) AS variance_amount,
    CASE 
        WHEN SUM(actual_spend) > SUM(allocated_budget) THEN 'Over Budget'
        ELSE 'Within Budget'
    END AS budget_status
FROM department_expenses
GROUP BY department, DATE_FORMAT(transaction_date, '%Y-%m')
ORDER BY billing_month DESC, variance_amount ASC;

-- 3. Executive MIS View for Direct Excel Power Query Connection
CREATE OR REPLACE VIEW vw_executive_mis_summary AS
SELECT 
    o.branch_location,
    o.department,
    COUNT(o.ticket_id) AS total_volume,
    AVG(o.turnaround_hours) AS avg_resolution_time,
    SUM(CASE WHEN o.priority = 'High' AND o.completion_status != 'Completed' THEN 1 ELSE 0 END) AS pending_high_priority
FROM operations_log o
WHERE o.report_date >= DATE_SUB(CURDATE(), INTERVAL 30 DAY)
GROUP BY o.branch_location, o.department;
