CREATE TABLE rel_ncm_cclasstrib (
  id BIGINT NOT NULL AUTO_INCREMENT,

  ncm CHAR(8) NOT NULL,
  cclasstrib CHAR(6) NOT NULL,

  vig_inicio DATE NOT NULL,
  vig_fim DATE NULL,
  permissao ENUM('PERMITIDO','VEDADO') NOT NULL,

  anexo VARCHAR(50) NULL,
  descricao_regra TEXT NULL,

  reducao_ibs_pct DECIMAL(6,2) NULL,
  reducao_cbs_pct DECIMAL(6,2) NULL,
  tipo_aliquota_cod TINYINT NULL,

  hash_registro CHAR(40) NOT NULL,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (id),

  UNIQUE KEY uq_regra (ncm, cclasstrib, vig_inicio, vig_fim, permissao),
  KEY idx_ncm (ncm),
  KEY idx_cclasstrib (cclasstrib),
  KEY idx_vigencia (vig_inicio, vig_fim),

  CONSTRAINT fk_rel_ncm_dim_ncm
    FOREIGN KEY (ncm) REFERENCES dim_ncm(ncm)
    ON UPDATE CASCADE ON DELETE RESTRICT,

  CONSTRAINT fk_rel_ncm_dim_cclasstrib
    FOREIGN KEY (cclasstrib) REFERENCES dim_cclasstrib(cclasstrib)
    ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
