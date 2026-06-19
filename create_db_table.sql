-- ① DB 생성 (없으면)
IF NOT EXISTS (SELECT name FROM sys.databases WHERE name = N'PharmDB')
BEGIN
    CREATE DATABASE PharmDB;
END
GO

USE PharmDB;
GO

-- ② 테이블 생성 (없으면)
IF NOT EXISTS (
    SELECT * FROM INFORMATION_SCHEMA.TABLES
    WHERE TABLE_NAME = 'Drug'
)
BEGIN
    CREATE TABLE Drug (
        한글상표명         NVARCHAR(200),
        업체명             NVARCHAR(200),
        약품규격           NVARCHAR(100),
        제품총수로제형구분 NVARCHAR(100),
        포장형태           NVARCHAR(100),
        품목기준코드       NVARCHAR(50),
        품목허가일자       NVARCHAR(20),
        전문일반           NVARCHAR(20),
        대표코드           NVARCHAR(50),
        표준코드           NVARCHAR(50)  NOT NULL,   -- PK
        제품코드일반명코드 NVARCHAR(50),
        비고               NVARCHAR(500),
        취소일자           NVARCHAR(20),
        양도양수조         NVARCHAR(10),
        양도양수종         NVARCHAR(10),
        일련번호수         NVARCHAR(50),
        일련번호생략사유   NVARCHAR(200),
        ATC코드            NVARCHAR(50),
        특수관리의약품판독장비구분 NVARCHAR(100),

        CONSTRAINT PK_Drug PRIMARY KEY (표준코드)
    );
END
GO
