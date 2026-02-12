CREATE TABLE rel_nbs_lc116_cclasstrib (
  id BIGINT NOT NULL AUTO_INCREMENT,

  nbs VARCHAR(30) NOT NULL,
  lc116 VARCHAR(30) NOT NULL,
  cclasstrib CHAR(6) NOT NULL,

  desc_item_lc116 TEXT NULL,
  desc_nbs TEXT NULL,

  ps_onerosa VARCHAR(10) NULL,
  adq_exterior VARCHAR(10) NULL,
  indop VARCHAR(50) NULL,
  local_incidencia_ibs VARCHAR(120) NULL,

  hash_registro CHAR(40) NOT NULL,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (id),

  UNIQUE KEY uq_serv (nbs, lc116, cclasstrib),
  KEY idx_nbs (nbs),
  KEY idx_lc116 (lc116),
  KEY idx_cclasstrib (cclasstrib),

  CONSTRAINT fk_rel_serv_dim_cclasstrib
    FOREIGN KEY (cclasstrib) REFERENCES dim_cclasstrib(cclasstrib)
    ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
