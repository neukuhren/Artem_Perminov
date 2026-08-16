-- PostgreSQL schema derived from candidate_data Google Sheet
-- Source: https://docs.google.com/spreadsheets/d/1Z6HogyXKwc2GHGnVa5BYEsLbkXn5fycWPkT5HfQzK1Y

CREATE TABLE dictionary (
    dictionary   VARCHAR(50) NOT NULL,
    code         VARCHAR(20) NOT NULL,
    description  VARCHAR(255),
    PRIMARY KEY (dictionary, code)
);

CREATE TABLE orders (
    order_date      DATE NOT NULL,
    order_id        VARCHAR(20) NOT NULL,
    order_line_id   VARCHAR(20) PRIMARY KEY,
    brand_code      VARCHAR(20) NOT NULL,
    sku_code        VARCHAR(20),
    quantity        INTEGER NOT NULL,
    list_price      NUMERIC(12, 2) NOT NULL,
    discount_pct    NUMERIC(5, 4) NOT NULL DEFAULT 0,
    order_status    VARCHAR(20) NOT NULL,
    channel_code    VARCHAR(20) NOT NULL
);

CREATE TABLE sales_1c (
    realization_date    DATE NOT NULL,
    document_no         VARCHAR(20) NOT NULL,
    order_id            VARCHAR(20) NOT NULL,
    order_line_id       VARCHAR(20) NOT NULL UNIQUE,
    legal_entity_code   VARCHAR(20) NOT NULL,
    brand_code          VARCHAR(20) NOT NULL,
    sku_code            VARCHAR(20) NOT NULL,
    quantity            INTEGER NOT NULL,
    revenue_ex_vat      NUMERIC(14, 2) NOT NULL,
    cogs                NUMERIC(14, 2) NOT NULL
);

CREATE TABLE payments (
    operation_id     VARCHAR(20) PRIMARY KEY,
    order_id         VARCHAR(20) NOT NULL,
    operation_type   VARCHAR(20) NOT NULL,
    amount           NUMERIC(14, 2) NOT NULL,
    commission       NUMERIC(14, 2) NOT NULL DEFAULT 0,
    operation_date   DATE NOT NULL
);

CREATE TABLE plan (
    month                DATE NOT NULL,
    brand_code           VARCHAR(20) NOT NULL,
    channel_code         VARCHAR(20) NOT NULL,
    revenue_plan_ex_vat  NUMERIC(14, 2) NOT NULL,
    orders_plan          INTEGER NOT NULL,
    PRIMARY KEY (month, brand_code, channel_code)
);

CREATE TABLE expenses (
    id                  SERIAL PRIMARY KEY,
    month               DATE NOT NULL,
    legal_entity_code   VARCHAR(20) NOT NULL,
    brand_code          VARCHAR(20) NOT NULL,
    channel_code        VARCHAR(20),
    expense_type        VARCHAR(30) NOT NULL,
    amount_ex_vat       NUMERIC(14, 2) NOT NULL
);

CREATE TABLE documents_register (
    period              DATE NOT NULL,
    legal_entity_code   VARCHAR(20) NOT NULL,
    document_type       VARCHAR(30) NOT NULL,
    expected            BOOLEAN NOT NULL,
    received            BOOLEAN NOT NULL,
    received_date       DATE,
    file_code           VARCHAR(20),
    PRIMARY KEY (period, legal_entity_code, document_type)
);

CREATE INDEX idx_orders_order_id ON orders (order_id);
CREATE INDEX idx_orders_brand ON orders (brand_code);
CREATE INDEX idx_orders_status ON orders (order_status);
CREATE INDEX idx_sales_realization ON sales_1c (realization_date);
CREATE INDEX idx_sales_brand ON sales_1c (brand_code);
CREATE INDEX idx_payments_order ON payments (order_id);
CREATE INDEX idx_payments_date ON payments (operation_date);
