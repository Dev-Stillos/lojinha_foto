<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
'ALTERAR O CÓD DO VENDEDOR PARA SESSÃO!!!!!!!!!!!!!!!!!!!!!!!! 2 LUGARES DIFERENTES
Dim COD_VENDEDOR
COD_VENDEDOR = Session("COD_VENDEDOR")

If Session("COD_VENDEDOR") = Empty Then
Response.Redirect("http://stillos.net/loja")
End if

Dim rs44, rs78 
'1 Verifica se a data é difente de vazia para processar apenas quando foi submetido o form
'2 Verifica o cód do pedido que foi gravado e redireciona para o passo 2

If Request.Form("VAL") <> "" Then

Dim Form_COD_FORMANDO1, Form_COD_FORMANDO2, Form_COD_FORMANDO3, Form_COD_FORMANDO4, Form_DATA_VENDA, Form_OBSERVACAO, ID_NEW
Form_COD_FORMANDO1 = Request.Form("COD_FORMANDO1") 
Form_COD_FORMANDO2 = Request.Form("COD_FORMANDO2") 
Form_COD_FORMANDO3 = Request.Form("COD_FORMANDO3") 
Form_COD_FORMANDO4 = Request.Form("COD_FORMANDO4") 
Form_DATA_VENDA    = Request.Form("DATA_VENDA") 
Form_OBSERVACAO	   = Request.Form("OBSERVACAO")


	AbrirConexao()		
	'Seleciona para verificar se há pedidos destes formandos que constam como inativos
	'1 Grava o novo pedido e redireciona
	objConexao.Execute("INSERT INTO TB_PEDIDOS("&_
					   "DATA_VENDA ,"&_
					   "COD_VENDEDOR ,"&_
					   "OBSERVACAO "&_
					   ") VALUES ("&sqlData(Form_DATA_VENDA)&","&COD_VENDEDOR&","&sqlTexto(Form_OBSERVACAO)&")")	
	
	
	'Verifica o último id registrado
		Set rs78 = objConexao.Execute("SELECT LAST_INSERT_ID() AS ULTIMO_ID FROM TB_PRODUCAO LIMIT 1")
			If not rs78.Eof then
				Dim ID_NEW_GRAVADO
				ID_NEW  = formatNumber(0&rs78("ULTIMO_ID"),0)
				ID_NEW_GRAVADO = rs78("ULTIMO_ID")
				'Grava os formandos na base
				
				If Form_COD_FORMANDO1 <> "" Then
					objConexao.Execute("INSERT INTO TB_PEDIDOS_FORMANDOS (COD_PEDIDO,COD_FORMANDO) VALUES ('"&ID_NEW_GRAVADO&"', '"&Form_COD_FORMANDO1&"')")
					
				End If
				
				If Form_COD_FORMANDO2 <> "" Then
					objConexao.Execute("INSERT INTO TB_PEDIDOS_FORMANDOS (COD_PEDIDO,COD_FORMANDO) VALUES ('"&ID_NEW_GRAVADO&"', '"&Form_COD_FORMANDO2&"')")
										Response.Write("ok2")
				End If
				
				If Form_COD_FORMANDO3 <> "" Then
					objConexao.Execute("INSERT INTO TB_PEDIDOS_FORMANDOS (COD_PEDIDO,COD_FORMANDO) VALUES ('"&ID_NEW_GRAVADO&"', '"&Form_COD_FORMANDO3&"')")
										Response.Write("ok3")
				End If
				
				If Form_COD_FORMANDO4 <> "" Then
					objConexao.Execute("INSERT INTO TB_PEDIDOS_FORMANDOS (COD_PEDIDO,COD_FORMANDO) VALUES ('"&ID_NEW_GRAVADO&"', '"&Form_COD_FORMANDO4&"')")
				End If
				
			else
				'Segurança caso não conseguir capturar o ID redireciona
				Response.Redirect("index.asp?msg=Desculpe houve uma falha momentânea no sistema, tentei em aprox. 5 min.")
			End If
			
		rs78.Close()
		Set rs78 = Nothing	 
		
	FecharConexao()
	
	'2-----------------
	Response.Redirect("pedidos_extras_parte1_formandos_confirmacao_endereco.asp?cod_pedido="&criptografar(ID_NEW))	

End If
	

%>



<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; chars44=iso-8859-1" />
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<title>Loja Virtual - Stillo's Produções e Eventos</title>
<style type="text/css">
<!--
.style3 {font-size: 13px}
-->
</style>
</head>
<script>

function mascara(o,f){
    v_obj=o
    v_fun=f
    setTimeout("execmascara()",1)
}

function execmascara(){
    v_obj.value=v_fun(v_obj.value)
}

function leech(v){
    v=v.replace(/o/gi,"0")
    v=v.replace(/i/gi,"1")
    v=v.replace(/z/gi,"2")
    v=v.replace(/e/gi,"3")
    v=v.replace(/a/gi,"4")
    v=v.replace(/s/gi,"5")
    v=v.replace(/t/gi,"7")
    return v
}

function soNumeros(v){
    return v.replace(/\D/g,"")
}

function telefone(v){
    v=v.replace(/\D/g,"")
    v=v.replace(/^(\d\d)(\d)/g,"($1) $2") 
    v=v.replace(/(\d{4})(\d)/,"$1-$2")   
    return v
}

function cpf(v){
    v=v.replace(/\D/g,"")                   
    v=v.replace(/(\d{3})(\d)/,"$1.$2")      
    v=v.replace(/(\d{3})(\d)/,"$1.$2")      
                                            
    v=v.replace(/(\d{3})(\d{1,2})$/,"$1-$2")
    return v
}

function cep(v){
    v.replace(/\D/g,"")               
    v=v.replace(/^(\d{5})(\d)/,"$1-$2") 
    return v
}

function cnpj(v){
    v=v.replace(/\D/g,"")                           
    v=v.replace(/^(\d{2})(\d)/,"$1.$2")             
    v=v.replace(/^(\d{2})\.(\d{3})(\d)/,"$1.$2.$3") 
    v=v.replace(/\.(\d{3})(\d)/,".$1/$2")         
    v=v.replace(/(\d{4})(\d)/,"$1-$2")              
    return v
}

function confirma() {
	
	if(YNconfirm("Os dados informados estão corretos?")){
			document.dados.submit();			
	}	
}

</script>
	<!--
VB Confirm SIM/NÃO
-->

<script language=javascript>
function YNconfirm(txt){
return typeof(suporteVBscript)=="undefined"?confirm(txt):VBconfirm(txt)==6
}
</script>



<script language="vbscript">
suporteVBscript=1
function VBconfirm(mensagem)

 VBconfirm=msgbox(mensagem,vbyesno)
end function

</script>

<body>
<table id="tb_p" align="center" cellpadding="0" cellspacing="0">
<tr>
<td><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<tr>
<td>
  <div align="center">

    <p><img style="pa" src="imagens/1_passo.jpg" width="688" height="80" /></p>
  </div></td>
</tr>
<tr>
<td align="center">
<div>
  <p align="center"><span class="style2">Confirma&ccedil;&atilde;o de Dados</span></p>
  <form style="margin:0px" method="post" name="dados" action="pedidos_extras_parte1_formandos_confirmacao.asp">
    <table width="98%" border="1" align="center" 	cellpadding="5" style="border-collapse:collapse">
<tr bgcolor="whitesmoke">
    <td width="10%"><div align="center"><strong>C&oacute;d.  Form. </strong></div></td>
    <td width="8%"><div align="center"><strong>&Aacute;lbum</strong></div></td>
    <td width="28%">
      <div align="center"><strong>Nome</strong></div></td>
    <td width="32%"><div align="center"><strong>Institui&ccedil;&atilde;o de Ensino</strong></div></td>
    <td width="22%"><div align="center"><strong>Status</strong></div></td>
  </tr>
  <%
Dim rs, rs2, sql, botao
Dim COD_FORMANDO1, COD_FORMANDO2, COD_FORMANDO3, COD_FORMANDO4
Dim DATA_VENDA, OBSERVACAO, QTD_FORMANDOS
QTD_FORMANDOS = 0
Dim ERRO
ERRO = "Não"

DATA_VENDA = ArrumaData(Request.Form("DATA_VENDA_DIA")&"/"&Request.Form("DATA_VENDA_MES")&"/"&Request.Form("DATA_VENDA_ANO"))
OBSERVACAO = Request.Form("OBSERVACAO")

COD_FORMANDO1 = Request.Form("COD_FORMANDO1")
COD_FORMANDO2 = Request.Form("COD_FORMANDO2")
COD_FORMANDO3 = Request.Form("COD_FORMANDO3")
COD_FORMANDO4 = Request.Form("COD_FORMANDO4")

If COD_FORMANDO1 <> Empty Then
COD_FORMANDO1 = Left(COD_FORMANDO1,Len(COD_FORMANDO1)-1)
End If

If COD_FORMANDO2 <> Empty Then
COD_FORMANDO2 = Left(COD_FORMANDO2,Len(COD_FORMANDO2)-1)
End If

If COD_FORMANDO3 <> Empty Then
COD_FORMANDO3 = Left(COD_FORMANDO3,Len(COD_FORMANDO3)-1)
End If

If COD_FORMANDO4 <> Empty Then
COD_FORMANDO4 = Left(COD_FORMANDO4,Len(COD_FORMANDO4)-1)
End If

'1) Quantos códigos de formandos foram inseridos
'2) Verifica se os códigos dos formandos são válidos
'3) Verifica se os códigos são realmente do vendedor logado
'4) Verifica se os códigos não constam como vendidos
'5) Caso forem mostra na tela os nomes dos formandos

AbrirConexao()


'1-----------------------

sql = 	"SELECT COD_FORMANDO, NOME_FORMANDO, ALBUM, COD_CONTRATO, SEMESTRE_CONCLUSAO, ANO_CONCLUSAO, VENDIDO FROM "&_
		"TB_FICHAS_IDENTIFICACAO WHERE "&_
		" (COD_FORMANDO="&sqlTexto(COD_FORMANDO1)&_
		" OR "&_
		" COD_FORMANDO="&sqlTexto(COD_FORMANDO2)&_
		" OR "&_
		" COD_FORMANDO="&sqlTexto(COD_FORMANDO3)&_
		" OR "&_
		" COD_FORMANDO="&sqlTexto(COD_FORMANDO4)&") ORDER BY NOME_FORMANDO"
		
Set rs = objConexao.Execute(sql)
	
	'2-----------------------
	If not rs.Eof Then
	'Significa que encontrou pelo menos 1 dos códigos informandos
		Dim COD_CONTRATO
		COD_CONTRATO = rs("COD_CONTRATO")
	
		While not rs.Eof
			
			sql = 	"SELECT COD_MOVIMENTACAO, COD_VENDEDOR FROM TB_FICHAS_IDENTIFICACAO_MOVIMENTACOES WHERE "&_
					"COD_FORMANDO="&rs("COD_FORMANDO")&" ORDER BY COD_MOVIMENTACAO DESC LIMIT 1"	
			
			Set rs2 = objConexao.Execute(sql)
					
					If not rs2.Eof Then
							'3-----------------------
							If rs2("COD_VENDEDOR") = COD_VENDEDOR Then
							'Significa que realmente é do vendedor logado
								'4-----------------------
								If rs("VENDIDO") = "2" then
								
									'5-----------------------
									'Verifica se existe o álbum cadastrado
									Set rs9887 = objConexao.Execute("SELECT COD_FORMANDO FROM TB_FICHAS_IDENTIFICACAO_MOVIMENTACOES  WHERE COD_FORMANDO="&rs("COD_FORMANDO")&" AND TIPO=0")
									
										If rs9887.Eof Then
												
											'6-----------------------
											'Exibe na tela
											'Contador
											
								QTD_FORMANDOS = QTD_FORMANDOS + 1
											%>
												<tr>
								<td>
								<div align="center"><%=digito(rs("COD_FORMANDO"))%>
								<input type="hidden" value="<%=rs("COD_FORMANDO")%>" name="COD_FORMANDO<%=QTD_FORMANDOS%>" />
								</div></td>
								<td><div align="center"><%=rs("ALBUM")%></div></td>
								<td><div align="left"><%=rs("NOME_FORMANDO")%></div></td>
								<td><div align="left"><%
			Dim rsTurma
			Set rsTurma = objConexao.Execute("SELECT DESCRICAO FROM TB_ENTIDADES WHERE COD_CONTRATO='"&COD_CONTRATO&"'")
				
				If not rsTurma.Eof Then
					Response.Write(rsTurma("DESCRICAO"))
				Else%>
					<span class="msg">Falha entidade de ensino não encontrada, informe ao depto. de informática.</span>
				<%End If
			
			rsTurma.Close
			Set rsTurma = Nothing
			%></div></td>
								<td><div align="right"><img src="imagens/icon_green.gif" width="16" height="15" /></div></td>
 									</tr>											
											<%
																			
										Else
										
										ERRO = "Sim"%>
											<tr>
											<td><div align="center"><%=digito(rs("COD_FORMANDO"))%></div></td>
											<td><div align="center"><%=rs("ALBUM")%></div></td>
											<td><div align="left"><%=rs("NOME_FORMANDO")%></div></td>
											<td><div align="left">
											  <%
			
			Set rsTurma = objConexao.Execute("SELECT DESCRICAO FROM TB_ENTIDADES WHERE COD_CONTRATO='"&COD_CONTRATO&"'")
				
				If not rsTurma.Eof Then
					Response.Write(rsTurma("DESCRICAO"))
				Else%>
                                              <span class="msg">Falha entidade de ensino n&atilde;o encontrada, informe ao depto. de inform&aacute;tica.</span>
                                              <%End If
			
			rsTurma.Close
			Set rsTurma = Nothing
			%>
											  </div></td>
											<td><div align="left">
                                              <table width="172" border="0" cellspacing="0" cellpadding="0">
                                                <tr>
                                                  <td width="145"><div align="left"><span class="red">Ficha cadastrada incompleta, favor informar ao Estoque o c&oacute;d da ficha para declara&ccedil;&atilde;o do &aacute;lbum </span></div></td>
                                                  <td width="27"><div align="right"><img src="imagens/icon_red.gif" width="16" height="15" /></div></td>
                                                </tr>
                                              </table>
											  </div></td>
											</tr>
											
										<%	
										End If
									
									
										rs9887.Close
										Set rs9887 = Nothing
									

								Else
									ERRO = "Sim"
									%>
									<tr>
									<td><div align="center"><%=digito(rs("COD_FORMANDO"))%></div></td>
									<td><div align="center"><%=rs("ALBUM")%></div></td>
									<td><div align="left"><%=rs("NOME_FORMANDO")%></div></td>
									<td><div align="left"><%
		
			Set rsTurma = objConexao.Execute("SELECT DESCRICAO FROM TB_ENTIDADES WHERE COD_CONTRATO='"&COD_CONTRATO&"'")
				
				If not rsTurma.Eof Then
					Response.Write(rsTurma("DESCRICAO"))
				Else%>
					<span class="msg">Falha entidade de ensino não encontrada, informe ao depto. de informática.</span>
				<%End If
			
			rsTurma.Close
			Set rsTurma = Nothing
			%></div></td>
									<td><div align="left">
									  <table width="100%" border="0" cellspacing="0" cellpadding="0">
                                        <tr>
                                          <td width="82%"><div align="left"><span class="red">N&atilde;o h&aacute; pedido anterior para este formando, por tanto lance da maneira normal e n&atilde;o como pedido extra.</span></div></td>
                                          <td width="18%"><div align="right"><img src="imagens/icon_red.gif" width="16" height="15" /></div></td>
                                        </tr>
                                      </table>
									</div></td>
 									</tr>
										
									<%
								End If
					
						
						Else
							ERRO = "Sim"
							%>
							<%
						End If		
							
							
					End If
					
			
			rs2.Close()
			Set rs2 = Nothing
		
		rs.MoveNext()
		Wend
	
	Else
	
	Response.Redirect("pedidos_extras_parte1_formandos.asp?msg=Códigos não encontrados ou inválidos, tente digitar novamente. Caso aparecer novamente está mensagem entre em contato com o Depto. Fotográfico.")
	
	End If
	

rs.Close()
Set rs = Nothing

FecharConexao()
%>
<tr>
    <td colspan="3">
      <div align="left"><strong>Data da Venda Informada:</strong> <%=DATA_VENDA%>
	  <input type="hidden" value="<%=DATA_VENDA%>" name="DATA_VENDA" />
	  </div></td>
    <td colspan="2"><div align="left"><strong>Obs.:</strong> <%=OBSERVACAO%>
      <input type="hidden" value="<%=OBSERVACAO%>" name="OBSERVACAO" />
	  <input type="hidden" value="1" name="VAL" />
    </div></td>
    </tr>
   <%If ERRO = "Sim" Then%>
<tr>
    <td colspan="5">
      <div align="left">
     
        <span class="red">Obs.:</span> <span class="red">Devido ao(s) erro(s) n&atilde;o &eacute; poss&iacute;vel avan&ccedil;ar, em caso de d&uacute;vidas contate o Depto. Fotogr&aacute;fico.</span>          </div></td></tr>
 <%End If%>
 <tr>
    <td colspan="5" style="padding-top:11px"><div align="center">
		<input name="voltar" type="button" onclick="history.go(-1)" value="VOLTAR" />
     	&nbsp; 
     	<%If ERRO = "Não" Then%>
         <input name="bot12" onclick="confirma()" type="button" value="AVAN&Ccedil;AR" />
     	<%End If%>
   
    </div></td>
  </tr>
</table>
  </form>
  <p>&nbsp;</p>
</div>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->
</body>
</html>