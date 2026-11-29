-- =============================================================================
-- 大岩AI (DataPrism) · MySQL 演练与联调测试库初始化脚本
-- 用途：生成确定性的 test1（14 行、4 个大区）及区域汇总视图 v_test1_region_summary，
--       供【SQL 逐位核对台】多级 CTE / BETWEEN / JOIN 演示，以及 F13 / F21 测试使用。
-- 使用方式（示例）：
--   mysql -h 127.0.0.1 -u root -p < samples/mysql_test_fixture.sql
-- =============================================================================

CREATE DATABASE IF NOT EXISTS `dataprism_demo`
  DEFAULT CHARACTER SET utf8mb4
  DEFAULT COLLATE utf8mb4_unicode_ci;

USE `dataprism_demo`;

DROP VIEW IF EXISTS `v_test1_region_summary`;
DROP TABLE IF EXISTS `test1`;

CREATE TABLE `test1` (
  `id`               INT NOT NULL PRIMARY KEY,
  `order_no`         VARCHAR(32) NOT NULL,
  `region`           VARCHAR(32) NOT NULL,
  `department`       VARCHAR(32) NOT NULL,
  `product_category` VARCHAR(32) NOT NULL,
  `sales_amount`     DECIMAL(14,2) NOT NULL,
  `profit_amount`    DECIMAL(14,2) NOT NULL,
  `order_status`     VARCHAR(24) NOT NULL,
  `order_date`       DATE NOT NULL,
  `order_month`      VARCHAR(7) GENERATED ALWAYS AS (DATE_FORMAT(`order_date`, '%Y-%m')) STORED
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

INSERT INTO `test1`
  (`id`, `order_no`, `region`, `department`, `product_category`, `sales_amount`, `profit_amount`, `order_status`, `order_date`)
VALUES
  (1,  'ORD-2026-001', '华东', '大客户一部', '工业软件', 280000.00, 84000.00, '已回款', '2026-01-12'),
  (2,  'ORD-2026-002', '华东', '大客户一部', '云算力包', 195000.00, 58500.00, '已回款', '2026-02-05'),
  (3,  'ORD-2026-003', '华东', '渠道二部',   '标准服务',  65000.00, 19500.00, '已回款', '2026-03-10'),
  (4,  'ORD-2026-004', '华南', '商业一部',   '工业软件', 220000.00, 70400.00, '已回款', '2026-01-22'),
  (5,  'ORD-2026-005', '华南', '商业二部',   '云算力包', 145000.00, 40600.00, '已回款', '2026-02-18'),
  (6,  'ORD-2026-006', '华南', '渠道部',     '标准服务', 125000.00, 31250.00, '待回款', '2026-03-01'),
  (7,  'ORD-2026-007', '华北', '政企一部',   '工业软件', 310000.00, 99200.00, '已回款', '2026-01-29'),
  (8,  'ORD-2026-008', '华北', '政企二部',   '云算力包', 160000.00, 44800.00, '已回款', '2026-02-24'),
  (9,  'ORD-2026-009', '华北', '渠道部',     '标准服务',  92000.00, 23000.00, '已回款', '2026-03-14'),
  (10, 'ORD-2026-010', '西南', '区域一部',   '工业软件', 180000.00, 54000.00, '已回款', '2026-01-19'),
  (11, 'ORD-2026-011', '西南', '区域二部',   '云算力包', 135000.00, 36450.00, '已回款', '2026-02-27'),
  (12, 'ORD-2026-012', '西南', '渠道部',     '标准服务',  88000.00, 21120.00, '待回款', '2026-03-20'),
  (13, 'ORD-2026-013', '华东', '商业二部',   '云算力包', 112000.00, 33600.00, '已回款', '2026-04-02'),
  (14, 'ORD-2026-014', '华北', '政企一部',   '工业软件', 150000.00, 45000.00, '已回款', '2026-04-11');

CREATE OR REPLACE VIEW `v_test1_region_summary` AS
SELECT
  `region`,
  COUNT(*) AS `order_count`,
  SUM(`sales_amount`) AS `total_sales`,
  SUM(`profit_amount`) AS `total_profit`
FROM `test1`
GROUP BY `region`;
