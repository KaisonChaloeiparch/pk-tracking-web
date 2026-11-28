CREATE DATABASE IF NOT EXISTS pk_tracking_db CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
USE pk_tracking_db;

CREATE TABLE IF NOT EXISTS import_batches (
    batch_id INT AUTO_INCREMENT PRIMARY KEY,
    file_name VARCHAR(255) NOT NULL,
    report_month VARCHAR(10) NOT NULL,
    total_lots INT DEFAULT 0,
    total_qty BIGINT DEFAULT 0,
    uploaded_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS production_lots (
    id INT AUTO_INCREMENT PRIMARY KEY,
    batch_id INT NOT NULL,
    lot_no VARCHAR(50) NOT NULL,
    main_lot VARCHAR(50),
    product_type VARCHAR(10),
    sect_code VARCHAR(10) NOT NULL,
    sect_name VARCHAR(50) NOT NULL,
    order_no VARCHAR(50),
    part_name VARCHAR(255),
    cust_code VARCHAR(50),
    do_no VARCHAR(50),
    qty INT DEFAULT 0,
    last_process VARCHAR(20),
    close_date DATE NULL,
    due_date DATE NULL,
    action_group ENUM('SALE', 'STORAGE') NOT NULL,
    sub_category ENUM('DUE_DATE', 'OVERSEA', 'NEXT_MONTH_FG', 'SUBLOT_PC') NOT NULL,
    destination VARCHAR(100) NOT NULL,
    INDEX idx_batch (batch_id),
    INDEX idx_cat (sub_category),
    INDEX idx_sect (sect_code),
    CONSTRAINT fk_batch FOREIGN KEY (batch_id) REFERENCES import_batches(batch_id) ON DELETE CASCADE
);