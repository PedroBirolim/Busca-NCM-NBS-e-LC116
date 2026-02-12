INSERT INTO rel_ncm_cclasstrib (
  ncm, cclasstrib, vig_inicio, vig_fim, permissao,
  anexo, descricao_regra, reducao_ibs_pct, reducao_cbs_pct, tipo_aliquota_cod,
  hash_registro
) VALUES (...)
ON DUPLICATE KEY UPDATE
  anexo=VALUES(anexo),
  descricao_regra=VALUES(descricao_regra),
  reducao_ibs_pct=VALUES(reducao_ibs_pct),
  reducao_cbs_pct=VALUES(reducao_cbs_pct),
  tipo_aliquota_cod=VALUES(tipo_aliquota_cod),
  hash_registro=VALUES(hash_registro);
