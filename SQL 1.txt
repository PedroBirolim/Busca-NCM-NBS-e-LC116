CREATE TABLE dim_ncm (
  ncm CHAR(8) NOT NULL,
  capitulo CHAR(2) NOT NULL,
  posicao CHAR(4) NOT NULL,
  subposicao CHAR(6) NOT NULL,

  desc_capitulo TEXT NULL,
  desc_posicao TEXT NULL,
  desc_subposicao TEXT NULL,
  desc_item TEXT NULL,
  desc_completa TEXT NULL,

  fonte_ato VARCHAR(100) NULL,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (ncm),
  KEY idx_dim_ncm_prefix (capitulo, posicao, subposicao)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
