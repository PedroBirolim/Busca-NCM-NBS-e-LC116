CREATE TABLE dim_cclasstrib (
  cclasstrib CHAR(6) NOT NULL,
  nome VARCHAR(255) NULL,
  descricao TEXT NULL,
  tipo_aliquota_txt VARCHAR(80) NULL,
  reducao_ibs_padrao DECIMAL(6,2) NULL,
  reducao_cbs_padrao DECIMAL(6,2) NULL,
  ind_redutor_bc TINYINT NULL,
  ind_gtrib_regular TINYINT NULL,

  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (cclasstrib)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
