CREATE TABLE IF NOT EXISTS rel_ncm_cclasstrib (
  ncm CHAR(8) NOT NULL,
  cclasstrib CHAR(6) NOT NULL,
  vig_inicio DATE NOT NULL,
  vig_fim DATE NULL,
  permissao ENUM('PERMITIDO','VEDADO') NOT NULL,
  anexo VARCHAR(50) NULL,
  descricao_regra TEXT NULL,
  reducao_ibs_pct DECIMAL(6,2) NULL,
  reducao_cbs_pct DECIMAL(6,2) NULL,
  tipo_aliquota_cod VARCHAR(20) NULL,
  ncm_desc_capitulo TEXT NULL,
  ncm_desc_posicao TEXT NULL,
  ncm_desc_subposicao TEXT NULL,
  ncm_desc_item TEXT NULL,
  ncm_desc_completa TEXT NULL,
  fonte_ato_ncm VARCHAR(200) NULL,
  hash_registro CHAR(8) NOT NULL,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (ncm, cclasstrib, vig_inicio, permissao, vig_fim)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS rel_nbs_lc116_cclasstrib (
  nbs VARCHAR(30) NOT NULL,
  lc116 VARCHAR(30) NOT NULL,
  cclasstrib CHAR(6) NOT NULL,
  desc_item_lc116 TEXT NULL,
  desc_nbs TEXT NULL,
  ps_onerosa VARCHAR(10) NULL,
  adq_exterior VARCHAR(10) NULL,
  indop VARCHAR(50) NULL,
  local_incidencia_ibs VARCHAR(120) NULL,
  hash_registro CHAR(8) NOT NULL,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (nbs, lc116, cclasstrib)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
