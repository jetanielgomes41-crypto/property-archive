"""(Property Archive) Contracts written by the program from a clause library (not from an uploaded Word model): the lease of a unit
(room, flat, house, parking space, shop, storage) and the works contract with a contractor (empreitada) or a plain
service contract (prestação de serviços).

Like the agreements of Production Studio: every clause can be switched off, edited, moved, and new clauses added or
taken from the company's own library. Fields fill the clauses ({marker}); a field left empty prints a line to fill in
by hand. The finished contract is a Word file, numbered, filed in the unit or the property (or in Contratos), and
recorded with its data so it can be opened again as the start of the next one.

The clause texts follow the Código Civil (arrendamento urbano, arts. 1064 to 1113; empreitada, arts. 1207 to 1230),
the NRAU (Lei 6/2006) and Lei 41/2015 (construction activity). They are a careful starting point, not legal advice.
"""
import json
import os
import re
import shutil
from datetime import date

import core
import contracts as ct

BLANK = "\u0000"          # marks a missing value inside a rendered text

# ---------------------------------------------------------------- the forms
# (key, label pt, label en, type, extra). Types: text, long, date, money, int, select, check, person.
UNIT_KINDS = ["room", "flat", "house", "parking", "shop", "storage", "other"]
PURPOSES = ["perm", "temp", "nonhab"]
RENEWALS = ["none", "renew"]
VAT_MODES = ["add", "reverse", "included"]
SUPPLY = ["contractor", "owner", "mixed"]

OPT_NAMES = {
    "pt": {"room": "Quarto", "flat": "Apartamento", "house": "Moradia", "parking": "Lugar de estacionamento", "shop": "Loja",
           "storage": "Arrecadação ou armazém", "other": "Outro espaço",
           "perm": "Habitação permanente", "temp": "Habitação não permanente (estudante, trabalho temporário)", "nonhab": "Fins não habitacionais",
           "none": "Sem renovação automática", "renew": "Renova-se automaticamente",
           "add": "Acresce IVA à taxa legal", "reverse": "IVA em autoliquidação (art. 2.º, n.º 1, j) CIVA)", "included": "IVA incluído no preço",
           "contractor": "Empreiteiro fornece os materiais", "owner": "Dono da obra fornece os materiais", "mixed": "Parte de cada um (ver exclusões)",
           "prev": "Mês anterior", "same": "Próprio mês",
           "empreitada": "Empreitada (obra)", "servicos": "Prestação de serviços"},
    "en": {"room": "Room", "flat": "Flat", "house": "House", "parking": "Parking space", "shop": "Shop", "storage": "Storage or warehouse",
           "other": "Other space", "perm": "Permanent home", "temp": "Non-permanent home (student, temporary work)", "nonhab": "Non-residential use",
           "none": "No automatic renewal", "renew": "Renews automatically",
           "add": "VAT added at the legal rate", "reverse": "VAT reverse charge (CIVA art. 2(1)(j))", "included": "VAT included in the price",
           "contractor": "Contractor supplies the materials", "owner": "Owner supplies the materials", "mixed": "Part each (see exclusions)",
           "prev": "Month before", "same": "Same month", "empreitada": "Works contract (empreitada)", "servicos": "Service contract"},
}

LEASE_FORM = [
    ("lease_h_kind", [
        ("unit_kind", "Tipo de imóvel arrendado", "Kind of property let", "select", UNIT_KINDS),
        ("purpose", "Finalidade", "Use", "select", PURPOSES),
        ("motive", "Motivo da habitação não permanente", "Reason for the non-permanent home", "text", {"show": "purpose=temp"}),
        ("activity", "Atividade a exercer", "Business carried out", "text", {"show": "purpose=nonhab", "hide": "unit_kind=parking"}),
    ]),
    ("lease_h_tenant", [
        ("t_pick", "Arrendatário", "Tenant", "person", {"prefix": "t_"}),
        ("t_name", "Nome", "Name", "text", {}), ("t_tax", "NIF", "Tax number", "text", {}),
        ("t_marital", "Estado civil", "Marital status", "text", {}), ("t_nationality", "Nacionalidade", "Nationality", "text", {}),
        ("t_id_type", "Documento de identificação", "Identity document", "text", {}),
        ("t_id_number", "N.º do documento", "Document number", "text", {}), ("t_id_valid", "Válido até", "Valid until", "date", {}),
        ("t_address", "Morada", "Address", "text", {}), ("t_email", "E-mail", "E-mail", "text", {}),
    ]),
    ("lease_h_guarantor", [
        ("g_on", "Há fiador", "There is a guarantor", "check", {}),
        ("g_name", "Nome do fiador", "Guarantor's name", "text", {"show": "g_on"}), ("g_tax", "NIF do fiador", "Guarantor's tax number", "text", {"show": "g_on"}),
        ("g_id_number", "Documento de identificação do fiador", "Guarantor's ID number", "text", {"show": "g_on"}),
        ("g_address", "Morada do fiador", "Guarantor's address", "text", {"show": "g_on"}),
    ]),
    ("lease_h_place", [
        ("unit_name", "Designação (Quarto 2, Lugar 14, 1.º Esq.)", "Name (Room 2, Space 14, 1st left)", "text", {}),
        ("address", "Morada", "Address", "text", {}), ("parish", "Freguesia", "Parish", "text", {}), ("municipality", "Concelho", "Municipality", "text", {}),
        ("artigo", "Artigo matricial", "Tax article", "text", {}), ("descricao", "Descrição predial n.º", "Land registry number", "text", {}),
        ("registry", "Conservatória do Registo Predial de", "Land registry office of", "text", {}),
        ("lic_number", "Licença de utilização n.º", "Use licence number", "text", {}), ("lic_date", "Data da licença", "Licence date", "date", {}),
        ("lic_entity", "Emitida por", "Issued by", "text", {}),
        ("ce_number", "Certificado energético n.º", "Energy certificate number", "text", {"hide": "unit_kind=parking"}),
        ("ce_class", "Classe energética", "Energy class", "text", {"hide": "unit_kind=parking"}),
        ("shared", "Partes comuns de uso partilhado", "Shared areas", "text", {"show": "unit_kind=room"}),
        ("plate", "Matrícula do veículo", "Car plate", "text", {"show": "unit_kind=parking"}),
        ("access", "Acesso (comando, cartão, chave)", "Access (remote, card, key)", "text", {"show": "unit_kind=parking"}),
        ("furnished", "Mobilado, com inventário anexo", "Furnished, with an inventory attached", "check", {"hide": "unit_kind=parking"}),
    ]),
    ("lease_h_term", [
        ("start", "Início", "Start", "date", {}), ("months", "Duração (meses)", "Length (months)", "int", {}),
        ("renewal", "Renovação", "Renewal", "select", RENEWALS), ("renew_years", "Período de renovação (anos)", "Renewal period (years)", "int", {"show": "renewal=renew"}),
        ("notice_days", "Aviso para não renovar (dias)", "Notice not to renew (days)", "int", {"show": "purpose=nonhab"}),
    ]),
    ("lease_h_money", [
        ("rent", "Renda mensal (€)", "Monthly rent (€)", "money", {}), ("due_day", "Pagar até ao dia", "Pay by day", "int", {}),
        ("rent_month", "Do mês", "Of the month", "select", ["prev", "same"]),
        ("iban", "IBAN para pagamento", "IBAN for payment", "text", {}),
        ("deposit", "Caução (€)", "Deposit (€)", "money", {}), ("deposit_days", "Devolver a caução em (dias)", "Return the deposit within (days)", "int", {}),
        ("advance", "Rendas pagas adiantadas", "Rents paid in advance", "int", {}),
        ("included", "Despesas incluídas na renda", "Costs included in the rent", "text", {}),
        ("tenant_pays", "Despesas a cargo do arrendatário", "Costs paid by the tenant", "text", {}),
    ]),
    ("lease_h_sign", [
        ("place", "Local de assinatura", "Place of signing", "text", {}), ("sign_date", "Data de assinatura", "Date of signing", "date", {}),
        ("court", "Tribunal da comarca de", "Court district of", "text", {}), ("copies", "N.º de exemplares", "Number of copies", "int", {}),
    ]),
]

WORKS_FORM = [
    ("works_h_kind", [
        ("variant", "Tipo de contrato", "Kind of contract", "select", ["empreitada", "servicos"]),
    ]),
    ("works_h_contractor", [
        ("c_pick", "Empreiteiro ou prestador", "Contractor or provider", "person", {"prefix": "c_"}),
        ("c_name", "Nome ou firma", "Name or company", "text", {}), ("c_tax", "NIF ou NIPC", "Tax number", "text", {}),
        ("c_address", "Sede ou morada", "Head office or address", "text", {}),
        ("c_license_kind", "Habilitação IMPIC", "IMPIC licence", "select", ["alvara", "certificado", "none"], ),
        ("c_license", "N.º do alvará ou certificado", "Licence or certificate number", "text", {"hide": "c_license_kind=none"}),
        ("c_rep", "Representado por", "Represented by", "text", {}), ("c_email", "E-mail", "E-mail", "text", {}),
    ]),
    ("works_h_job", [
        ("address", "Morada do imóvel", "Property address", "text", {}), ("artigo", "Artigo matricial", "Tax article", "text", {}),
        ("description", "Trabalhos a executar", "Works to carry out", "long", {}),
        ("annexes", "Documentos anexos (orçamento, projeto, mapa de acabamentos)", "Attached documents (quote, project, finishes)", "text", {}),
        ("exclusions", "Fica excluído do preço", "Not included in the price", "text", {}),
        ("supply", "Materiais", "Materials", "select", SUPPLY),
    ]),
    ("works_h_money", [
        ("price", "Preço (€)", "Price (€)", "money", {}), ("vat", "IVA", "VAT", "select", VAT_MODES),
        ("plan", "Plano de pagamentos", "Payment plan", "plan", {}),
        ("pay_days", "Pagar em (dias após a fatura)", "Pay within (days after the invoice)", "int", {}),
        ("retention", "Retenção de garantia (%)", "Retention (%)", "int", {"show": "variant=empreitada"}),
    ]),
    ("works_h_term", [
        ("start", "Início dos trabalhos", "Start of works", "date", {}), ("end", "Conclusão até", "Finish by", "date", {}),
        ("penalty_day", "Multa por dia de atraso (€)", "Penalty per day late (€)", "money", {}),
        ("penalty_max", "Limite da multa (% do preço)", "Penalty cap (% of the price)", "int", {}),
        ("warranty", "Garantia (anos)", "Warranty (years)", "int", {"show": "variant=empreitada"}),
        ("final_months", "Receção definitiva após (meses)", "Final acceptance after (months)", "int", {"show": "variant=empreitada"}),
        ("insurance", "Seguro de responsabilidade civil mínimo (€)", "Minimum liability insurance (€)", "money", {}),
    ]),
    ("lease_h_sign", [
        ("place", "Local de assinatura", "Place of signing", "text", {}), ("sign_date", "Data de assinatura", "Date of signing", "date", {}),
        ("court", "Tribunal da comarca de", "Court district of", "text", {}), ("copies", "N.º de exemplares", "Number of copies", "int", {}),
    ]),
]
SEC_NAMES = {
    "pt": {"lease_h_kind": "Imóvel e finalidade", "lease_h_tenant": "Arrendatário", "lease_h_guarantor": "Fiador", "lease_h_place": "Identificação do locado",
           "lease_h_term": "Prazo", "lease_h_money": "Renda, caução e despesas", "lease_h_sign": "Assinatura",
           "works_h_kind": "Contrato", "works_h_contractor": "Empreiteiro ou prestador", "works_h_job": "Obra ou serviço",
           "works_h_money": "Preço e pagamento", "works_h_term": "Prazos e garantias"},
    "en": {"lease_h_kind": "Property and use", "lease_h_tenant": "Tenant", "lease_h_guarantor": "Guarantor", "lease_h_place": "The property let",
           "lease_h_term": "Term", "lease_h_money": "Rent, deposit and costs", "lease_h_sign": "Signing",
           "works_h_kind": "Contract", "works_h_contractor": "Contractor or provider", "works_h_job": "Works or service",
           "works_h_money": "Price and payment", "works_h_term": "Terms and warranties"},
}
LICENSE_NAMES = {"alvara": "Alvará", "certificado": "Certificado de empreiteiro", "none": "Sem habilitação IMPIC"}

LEASE_DEFAULTS = {"unit_kind": "room", "purpose": "perm", "months": 12, "renewal": "renew", "renew_years": 3, "notice_days": 60, "due_day": 8,
                  "rent_month": "prev", "deposit_days": 30, "advance": 0, "copies": 2, "shared": "cozinha, sala e casas de banho",
                  "included": "", "tenant_pays": ""}
WORKS_DEFAULTS = {"variant": "empreitada", "vat": "add", "supply": "contractor", "pay_days": 15, "retention": 5, "penalty_max": 10,
                  "warranty": 5, "final_months": 12, "insurance": "50000", "copies": 2, "c_license_kind": "alvara",
                  "plan": [{"desc": "Na adjudicação", "pct": "30"}, {"desc": "A meio da obra, com auto de medição", "pct": "40"},
                           {"desc": "Na receção provisória", "pct": "30"}]}


# ---------------------------------------------------------------- clause texts
# Markers: {field} (a form value or a sentence the program makes) and {c:id} (the number of another clause).
def landlord(d, comp, co_name, co_email):
    """Who lets the property: here the company itself. (Property Archive, where the owner lets it through the agency,
    redefines this.) Returns the party text, the name for the signature and the e-mail."""
    return comp, co_name, co_email


def lease_clauses(kind, purpose):
    park = kind == "parking"
    room = kind == "room"
    hab = purpose in ("perm", "temp") and not park
    out = [("objeto", "Objeto", "Pelo presente contrato, o Senhorio dá de arrendamento ao Arrendatário {locado}.", True)]
    out.append(("licenca", "Licença e certificado energético", "{licenca}", True))
    if park:
        out.append(("fim", "Fim", "O locado destina-se exclusivamente ao estacionamento do veículo com a matrícula {plate}, ou de outro que o "
                    "Arrendatário indique por escrito ao Senhorio, não podendo ser usado para outro fim, nomeadamente armazenagem, oficina ou habitação.", True))
    elif purpose == "nonhab":
        out.append(("fim", "Fim", "O locado destina-se exclusivamente ao exercício da atividade de {activity}, cabendo ao Arrendatário obter as "
                    "licenças e autorizações que essa atividade exija e suportar os respetivos custos.", True))
    elif purpose == "temp":
        out.append(("fim", "Fim", "O locado destina-se a habitação não permanente do Arrendatário, por motivo de {motive}, nos termos do n.º 3 do "
                    "artigo 1095.º do Código Civil, não lhe podendo ser dado outro uso.", True))
    else:
        out.append(("fim", "Fim", "O locado destina-se exclusivamente a habitação permanente do Arrendatário, não lhe podendo ser dado outro uso.", True))
    out.append(("prazo", "Prazo", "O arrendamento tem início em {start} e é celebrado pelo prazo certo de {duration}, terminando em {end}. {renewal_txt}", True))
    if hab:
        out.append(("cessacao", "Oposição à renovação e denúncia", "Qualquer das partes pode opor-se à renovação do contrato, e o Arrendatário pode "
                    "denunciá-lo, nos termos e com a antecedência previstos nos artigos 1097.º e 1098.º do Código Civil. As comunicações fazem-se por "
                    "carta registada com aviso de receção.", True))
    else:
        out.append(("cessacao", "Oposição à renovação e denúncia", "Qualquer das partes pode opor-se à renovação do contrato mediante comunicação "
                    "escrita à outra, por carta registada com aviso de receção, com a antecedência mínima de {notice_days} dias em relação ao termo do "
                    "contrato ou da renovação em curso. O Arrendatário pode denunciar o contrato a todo o tempo, com a mesma antecedência.", True))
    out.append(("renda", "Renda", "A renda mensal é de {rent} € ({rent_words}), a pagar até ao dia {due_day} do {rent_month_txt} àquele a que "
                "respeitar, por transferência bancária para a conta com o IBAN {iban}, ou por outro meio que o Senhorio indique por escrito. "
                "{first_payment}", True))
    out.append(("atualizacao", "Atualização da renda", "A renda pode ser atualizada anualmente pelo coeficiente publicado nos termos do artigo 24.º "
                "do NRAU (Lei n.º 6/2006, de 27 de fevereiro), mediante comunicação escrita do Senhorio com a antecedência mínima de 30 dias. "
                "A primeira atualização pode ser exigida um ano após o início do contrato.", True))
    out.append(("caucao", "Caução", "Para garantia das obrigações assumidas, o Arrendatário entrega nesta data ao Senhorio a quantia de {deposit} € "
                "({deposit_words}), a título de caução, que não vence juros e não pode ser usada para pagar rendas. A caução é devolvida no prazo "
                "de {deposit_days} dias após a entrega do locado, deduzidos os valores de rendas, encargos ou danos que estejam em dívida, "
                "com a indicação discriminada de cada valor retido.", True))
    out.append(("despesas", "Despesas e encargos", "{costs_txt}", True))
    if room:
        out.append(("partes", "Quarto e partes comuns", "O quarto é de uso individual do Arrendatário e não pode ser ocupado por mais de uma pessoa. "
                    "O Arrendatário tem direito ao uso, partilhado com os restantes ocupantes, de {shared}, que deve manter limpas e arrumadas.", True))
        out.append(("regras", "Regras da casa", "O Arrendatário obriga-se a cumprir as regras de utilização da casa entregues com este contrato, "
                    "nomeadamente quanto a horários de silêncio, limpeza das partes comuns e visitas. Não pode receber hóspedes para pernoitar sem "
                    "acordo prévio do Senhorio.", True))
    if park:
        out.append(("acesso", "Acesso e utilização do parque", "O acesso ao lugar faz-se por {access}, que o Senhorio entrega ao Arrendatário e "
                    "que este devolve no fim do contrato. O Arrendatário não pode deixar no lugar combustíveis, objetos ou veículos sem condições de "
                    "circulação, e responde pelos danos que o seu veículo cause no parque.", True))
    out.append(("conservacao", "Conservação e obras", "O Arrendatário obriga-se a manter o locado no estado em que o recebe, ressalvadas as "
                "deteriorações inerentes a uma prudente utilização, e a avisar de imediato o Senhorio de qualquer avaria ou dano. Não pode fazer "
                "obras ou alterações no locado sem autorização escrita do Senhorio, salvo as reparações urgentes previstas na lei. As obras "
                "autorizadas ficam a fazer parte do locado, sem direito a indemnização ou retenção.", True))
    out.append(("inventario", "Mobiliário e equipamento", "O locado é entregue mobilado e equipado conforme o inventário anexo, assinado pelas partes, "
                "que faz parte deste contrato. O Arrendatário responde pela perda ou dano dos bens inventariados que não resulte do seu uso normal.",
                bool(not park)))
    out.append(("condominio", "Regulamento do condomínio", "O Arrendatário obriga-se a cumprir o regulamento do condomínio do prédio, de que "
                "recebe cópia, e responde pelos prejuízos que o seu incumprimento cause ao Senhorio.", kind in ("flat", "parking", "storage")))
    out.append(("cedencia", "Cedência a terceiros", "O Arrendatário não pode subarrendar, ceder, emprestar ou por qualquer forma proporcionar a "
                "terceiros o gozo total ou parcial do locado, nem nele explorar alojamento local, sem autorização escrita do Senhorio.", True))
    out.append(("animais", "Animais", "A permanência de animais de companhia no locado depende de autorização escrita do Senhorio, ficando o "
                "Arrendatário responsável pelos danos que causem.", False))
    out.append(("seguro", "Seguro", "O Arrendatário obriga-se a manter em vigor, durante o contrato, um seguro de responsabilidade civil que cubra os "
                "danos causados no locado e a terceiros, entregando cópia da apólice ao Senhorio.", purpose == "nonhab" and not park))
    out.append(("fiador", "Fiança", "{guarantor_name} constitui-se fiador e principal pagador de todas as obrigações do Arrendatário emergentes deste "
                "contrato e das suas renovações, incluindo as atualizações de renda, renunciando ao benefício da excussão prévia.", False))
    out.append(("restituicao", "Restituição do locado", "Findo o contrato, o Arrendatário entrega o locado livre de pessoas e de bens que não "
                "pertençam ao Senhorio, limpo e no estado em que o recebeu, bem como todas as chaves{keys_txt}. Se não o restituir, paga até à "
                "restituição o valor da renda a título de indemnização, elevado ao dobro em caso de mora, nos termos do artigo 1045.º do Código Civil.", True))
    out.append(("comunicacoes", "Comunicações", "As comunicações entre as partes fazem-se por escrito para as moradas indicadas neste contrato, nos "
                "termos dos artigos 9.º a 12.º do NRAU. Para assuntos correntes as partes aceitam também o correio eletrónico: Senhorio {landlord_email}; "
                "Arrendatário {t_email}.", True))
    out.append(("fiscal", "Obrigações fiscais", "O Senhorio comunica este contrato à Autoridade Tributária e Aduaneira e paga o imposto do selo devido, "
                "nos termos do artigo 60.º do Código do Imposto do Selo, e emite os recibos de renda eletrónicos.", True))
    out.append(("dados", "Dados pessoais", "As partes autorizam o tratamento dos seus dados pessoais apenas para a execução deste contrato e o "
                "cumprimento das obrigações legais que dele decorrem, nos termos do Regulamento Geral sobre a Proteção de Dados.", True))
    out.append(("foro", "Lei e foro", "Em tudo o que este contrato não preveja aplicam-se o Código Civil e o NRAU. Para os litígios dele emergentes é "
                "competente o tribunal da comarca de {court}.", True))
    return out


def works_clauses(variant):
    if variant == "servicos":
        return [
            ("objeto", "Objeto", "O Cliente contrata o Prestador, que aceita, para prestar os seguintes serviços no imóvel sito em {address}: {description}.", True),
            ("autonomia", "Autonomia do prestador", "O Prestador executa os serviços com autonomia técnica, com os seus próprios meios e sob a sua "
             "responsabilidade, sem subordinação ao Cliente e sem horário imposto, não existindo entre as partes qualquer relação de trabalho.", True),
            ("prazo", "Prazo", "Os serviços começam em {start} e ficam concluídos até {end}.", True),
            ("preco", "Preço", "Pelos serviços o Cliente paga {price} € ({price_words}), {vat_txt}. {exclusions_txt}", True),
            ("pagamento", "Pagamento", "O preço é pago da seguinte forma:\n{plan_txt}\nCada pagamento é feito no prazo de {pay_days} dias após a receção da "
             "fatura ou do recibo, depois de o Cliente confirmar a execução dos serviços correspondentes.", True),
            ("materiais", "Materiais e equipamento", "{supply_txt}", True),
            ("qualidade", "Qualidade e correções", "O Prestador obriga-se a executar os serviços com diligência e segundo as boas práticas da sua "
             "profissão, e a corrigir à sua custa, no prazo que o Cliente razoavelmente lhe fixar, o que não estiver bem executado.", True),
            ("seguro", "Seguro", "O Prestador mantém em vigor seguro de responsabilidade civil com capital mínimo de {insurance} € e, se tiver "
             "trabalhadores, seguro de acidentes de trabalho, entregando cópia das apólices antes de começar.", True),
            ("multa", "Atraso", "Por cada dia de atraso na conclusão que lhe seja imputável, o Prestador paga ao Cliente {penalty_day} €, até ao limite "
             "de {penalty_max} % do preço.", False),
            ("confidencialidade", "Confidencialidade", "O Prestador mantém confidencial toda a informação a que tenha acesso sobre o Cliente e o imóvel.", True),
            ("resolucao", "Resolução", "Qualquer das partes pode resolver o contrato por incumprimento grave da outra, mediante comunicação escrita. "
             "Em caso de resolução, o Cliente paga apenas os serviços bem executados até essa data.", True),
            ("comunicacoes", "Comunicações", "As comunicações fazem-se por escrito para as moradas e endereços de correio eletrónico indicados neste "
             "contrato: Cliente {co_email}; Prestador {c_email}.", True),
            ("dados", "Dados pessoais", "As partes tratam os dados pessoais trocados apenas para a execução deste contrato, nos termos do Regulamento "
             "Geral sobre a Proteção de Dados.", True),
            ("foro", "Lei e foro", "Este contrato rege-se pela lei portuguesa. Para os litígios dele emergentes é competente o tribunal da comarca de {court}.", True),
        ]
    return [
        ("objeto", "Objeto", "O Dono da Obra encarrega o Empreiteiro, que aceita, da execução dos seguintes trabalhos no imóvel sito em {address}{artigo_txt}: "
         "{description}. Fazem parte deste contrato os seguintes documentos, que o Empreiteiro declara conhecer: {annexes}.", True),
        ("habilitacao", "Habilitação do empreiteiro", "{license_txt}", True),
        ("preco", "Preço", "O preço global da empreitada é de {price} € ({price_words}), {vat_txt}. O preço inclui mão de obra, {supply_short}equipamentos, "
         "transporte, montagem e desmontagem de estaleiro, remoção de entulhos e tudo o que for necessário à boa execução da obra. {exclusions_txt}", True),
        ("pagamento", "Pagamento", "O preço é pago da seguinte forma:\n{plan_txt}\nCada pagamento é feito no prazo de {pay_days} dias após a receção da "
         "fatura, depois de o Dono da Obra confirmar a execução dos trabalhos correspondentes.", True),
        ("retencao", "Retenção de garantia", "Em cada pagamento o Dono da Obra retém {retention} % do valor faturado, como garantia de boa execução, "
         "a libertar com a receção definitiva da obra, nos termos da cláusula {c:rececao}.", True),
        ("prazo", "Prazo", "Os trabalhos começam em {start} e ficam concluídos até {end}. O prazo só é prorrogado por acordo escrito, ou por facto "
         "imputável ao Dono da Obra, caso fortuito ou de força maior, comunicados por escrito logo que conhecidos.", True),
        ("multa", "Atraso", "Por cada dia de atraso na conclusão que lhe seja imputável, o Empreiteiro paga ao Dono da Obra {penalty_day} €, até ao limite "
         "de {penalty_max} % do preço, sem prejuízo do direito à resolução do contrato e à indemnização pelo dano excedente.", True),
        ("alteracoes", "Trabalhos a mais e alterações", "Os trabalhos a mais, a menos ou as alterações ao que foi contratado só são executados com "
         "acordo escrito prévio do Dono da Obra, que fixe o preço e o efeito no prazo. Os trabalhos feitos sem esse acordo não são pagos.", True),
        ("materiais", "Materiais", "{supply_txt} Os materiais aplicados são novos, de boa qualidade e conformes ao orçamento e aos documentos anexos. "
         "O Dono da Obra pode recusar os que não cumpram estas condições.", True),
        ("execucao", "Execução e estaleiro", "O Empreiteiro executa a obra segundo as regras da arte, a legislação aplicável e os documentos anexos, "
         "dirige os seus trabalhadores e responde pelos subempreiteiros. Mantém a obra limpa e segura, cumpre os horários e regras do condomínio "
         "e encaminha os resíduos de construção e demolição para operador licenciado, entregando os comprovativos ao Dono da Obra.", True),
        ("seguranca", "Segurança e trabalhadores", "O Empreiteiro cumpre as regras de segurança e saúde no trabalho aplicáveis aos estaleiros e é o "
         "único responsável pelos seus trabalhadores e subempreiteiros, que não têm qualquer vínculo com o Dono da Obra.", True),
        ("seguros", "Seguros", "O Empreiteiro mantém em vigor durante a obra seguro de acidentes de trabalho para todos os que nela trabalhem e seguro "
         "de responsabilidade civil com capital mínimo de {insurance} €, entregando cópia das apólices antes do início dos trabalhos.", True),
        ("subempreitada", "Subempreitadas", "O Empreiteiro só pode subcontratar parte dos trabalhos com autorização escrita do Dono da Obra, "
         "mantendo-se responsável por eles.", True),
        ("fiscalizacao", "Fiscalização", "O Dono da Obra, ou quem ele indicar, pode verificar a obra a todo o tempo, sem perturbar o andamento dos "
         "trabalhos, nos termos do artigo 1209.º do Código Civil.", True),
        ("rececao", "Receção da obra", "Concluídos os trabalhos, as partes verificam a obra em conjunto e lavram auto de receção provisória, onde ficam "
         "registados os defeitos encontrados e o prazo para os corrigir. Decorridos {final_months} meses sobre a receção provisória, e corrigidos "
         "os defeitos, lavra-se auto de receção definitiva.", True),
        ("garantia", "Garantia", "O Empreiteiro garante a obra pelo prazo de {warranty} anos a contar da receção provisória, nos termos do artigo "
         "1225.º do Código Civil, obrigando-se a eliminar à sua custa os defeitos que surjam nesse prazo, no prazo razoável que o Dono da Obra "
         "lhe fixar depois de os denunciar.", True),
        ("resolucao", "Resolução", "O Dono da Obra pode resolver o contrato, por comunicação escrita, se o Empreiteiro abandonar a obra, exceder o "
         "prazo em mais de 30 dias, executar trabalhos com defeitos graves que não corrija ou deixar de estar habilitado, pagando apenas os "
         "trabalhos bem executados até essa data. O Dono da Obra pode ainda desistir da obra nos termos do artigo 1229.º do Código Civil.", True),
        ("comunicacoes", "Comunicações", "As comunicações fazem-se por escrito para as moradas e endereços de correio eletrónico indicados neste "
         "contrato: Dono da Obra {co_email}; Empreiteiro {c_email}.", True),
        ("dados", "Dados pessoais", "As partes tratam os dados pessoais trocados apenas para a execução deste contrato, nos termos do Regulamento "
         "Geral sobre a Proteção de Dados.", True),
        ("foro", "Lei e foro", "Em tudo o que este contrato não preveja aplica-se o regime da empreitada do Código Civil (artigos 1207.º a 1230.º). "
         "Para os litígios dele emergentes é competente o tribunal da comarca de {court}.", True),
    ]


def default_clauses(kind, data):
    data = data or {}
    if kind == "lease":
        raw = lease_clauses(data.get("unit_kind") or "room", data.get("purpose") or "perm")
    elif kind == "works":
        raw = works_clauses(data.get("variant") or "empreitada")
    else:
        raw = CLAUSE_FNS[kind](data)
    out = []
    for cid, title, text, on in raw:
        if cid == "fiador":
            on = bool(data.get("g_on"))
        if cid == "inventario":
            on = bool(data.get("furnished")) and on
        if cid == "caucao" and data.get("rental_id") and not _num(data.get("deposit")):
            on = False
        if cid == "retencao":
            on = (core._int(data.get("retention")) or 0) > 0
        out.append({"id": cid, "title": title, "text": text, "on": bool(on), "custom": False})
    return out


def defaults(kind):
    return dict(DEFAULTS.get(kind, LEASE_DEFAULTS), kind=kind, sign_date=date.today().isoformat())


# ---------------------------------------------------------------- filling
def _num(v):
    return core._num(v)


def _money(v):
    n = _num(v)
    return ct.money_pt(n) if n is not None else ""


def _words(v):
    n = _num(v)
    return ct.euros_words(n) if n is not None else ""


def _plus_months(iso, months):
    from datetime import timedelta
    try:
        end = date.fromisoformat(core.add_months(iso, months)) - timedelta(days=1)
        return end.isoformat()
    except Exception:
        return ""


def _months_txt(n):
    if n % 12 == 0 and n >= 12:
        y = n // 12
        return f"{y} ({ct.number_words(y)}) {'ano' if y == 1 else 'anos'}"
    return f"{n} ({ct.number_words(n)}) {'mês' if n == 1 else 'meses'}"


def company_block(s):
    c = s.get("company") or {}
    con = core.db(s)
    try:
        c0 = con.execute("SELECT name, tax_id FROM companies ORDER BY id LIMIT 1").fetchone()
    finally:
        con.close()
    name = c.get("name") or (c0[0] if c0 else "")
    nipc = c.get("nipc") or (c0[1] if c0 else "")
    parts = [f"{name.upper()}", f"pessoa coletiva n.º {nipc}" if nipc else "", f"com sede em {c['hq']}" if c.get("hq") else "",
             f"matriculada na Conservatória do Registo Comercial de {c['registry']}" if c.get("registry") else "",
             f"com o capital social de {c['capital']} euros" if c.get("capital") else "",
             f"neste ato representada por {c['manager']}, na qualidade de gerente" if c.get("manager") else ""]
    return ", ".join(x for x in parts if x), name, c.get("email") or ""


def context(kind, d, s):
    """Every marker the clauses can use: the form values and the sentences the program builds from them."""
    ctx = {k: v for k, v in d.items() if isinstance(v, (str, int, float)) and k not in ("kind",)}
    for k, v in list(ctx.items()):
        if isinstance(v, str):
            ctx[k] = v.strip()
    dates = {f[0] for _, F in FORMS.get(kind, []) for f in F if f[3] == "date"} | {"start", "end", "lic_date", "t_id_valid", "sign_date"}
    for k in dates:
        if ctx.get(k):
            ctx[k] = ct.fmt_date(ctx[k])
    _, co_name, co_email = company_block(s)
    ctx["co_email"] = co_email
    ctx["landlord_email"] = landlord(d, "", co_name, co_email)[2]
    ctx["co_name"] = co_name
    if kind == "lease":
        k = d.get("unit_kind") or "room"
        months = core._int(d.get("months")) or 0
        if months:
            ctx["duration"] = _months_txt(months)
            if d.get("start"):
                ctx["end"] = ct.fmt_date(_plus_months(d["start"], months))
        if d.get("renewal") == "renew":
            y = core._int(d.get("renew_years")) or 0
            ctx["renewal_txt"] = (f"Findo o prazo, o contrato renova-se automaticamente por períodos sucessivos de {_months_txt(y * 12)}, salvo oposição "
                                  f"à renovação nos termos da cláusula {{c:cessacao}}.") if y else "Findo o prazo, o contrato renova-se automaticamente por períodos sucessivos de {renew_years}."
        else:
            ctx["renewal_txt"] = "O contrato não se renova automaticamente e caduca no seu termo."
        ctx["rent"] = _money(d.get("rent"))
        ctx["rent_words"] = _words(d.get("rent"))
        ctx["deposit"] = _money(d.get("deposit"))
        ctx["deposit_words"] = _words(d.get("deposit"))
        ctx["rent_month_txt"] = "mês anterior" if d.get("rent_month", "prev") == "prev" else "próprio mês"
        adv = core._int(d.get("advance")) or 0
        ctx["first_payment"] = ("Com a assinatura deste contrato o Arrendatário paga a renda do primeiro mês"
                                + (f" e, adiantadamente, {adv} ({ct.number_words(adv)}) {'renda' if adv == 1 else 'rendas'}, por acordo das partes nos termos do n.º 1 do artigo 1076.º do Código Civil." if adv else "."))
        inc, ten = str(d.get("included") or "").strip(), str(d.get("tenant_pays") or "").strip()
        costs = []
        if inc:
            costs.append(f"A renda inclui {inc}.")
        if ten:
            costs.append(f"São da responsabilidade do Arrendatário {ten}, devendo, quando for o caso, celebrar os contratos de fornecimento em seu nome.")
        costs.append("São da responsabilidade do Senhorio o imposto municipal sobre imóveis e" +
                     (" os encargos ordinários do condomínio." if k in ("flat", "parking", "storage", "room") else " os encargos de conservação ordinária que a lei lhe atribua."))
        ctx["costs_txt"] = " ".join(costs)
        where = ", ".join(x for x in (d.get("address"), f"freguesia de {d['parish']}" if d.get("parish") else "",
                                      f"concelho de {d['municipality']}" if d.get("municipality") else "") if x)
        mat = []
        if d.get("artigo"):
            mat.append(f"inscrito na matriz predial urbana sob o artigo {d['artigo']}")
        if d.get("descricao"):
            mat.append(f"descrito na Conservatória do Registo Predial de {d.get('registry') or '{registry}'} sob o n.º {d['descricao']}")
        mat_txt = (", " + " e ".join(mat)) if mat else ", inscrito na matriz predial urbana sob o artigo {artigo}"
        name = d.get("unit_name") or ""
        lead = {"room": f"o quarto {('designado por ' + name) if name else '{unit_name}'}, com o uso partilhado das partes comuns indicadas na cláusula {{c:partes}}, situado no imóvel sito em ",
                "flat": f"a fração {name + ' ' if name else ''}destinada a habitação, sita em ",
                "house": f"a moradia {name + ' ' if name else ''}destinada a habitação, sita em ",
                "parking": f"o lugar de estacionamento {('n.º ' + name) if name else '{unit_name}'}, situado no parque do prédio sito em ",
                "shop": f"a loja {name + ' ' if name else ''}sita em ", "storage": f"a arrecadação {name + ' ' if name else ''}sita em ",
                "other": f"o espaço {name + ' ' if name else ''}sito em "}[k if k in UNIT_KINDS else "other"]
        ctx["locado"] = lead + (where or "{address}") + mat_txt
        lic = []
        if d.get("lic_number"):
            lic.append(f"O locado dispõe da licença de utilização n.º {d['lic_number']}" + (f", emitida em {ct.fmt_date(d['lic_date'])}" if d.get("lic_date") else "")
                       + (f" pela {d['lic_entity']}" if d.get("lic_entity") else "") + ".")
        else:
            lic.append("O locado dispõe da licença de utilização n.º {lic_number}, emitida em {lic_date} pela {lic_entity}.")
        if k != "parking":
            lic.append("O certificado energético do locado tem o n.º {ce_number} e a classe energética {ce_class}, e foi exibido ao Arrendatário.")
        ctx["licenca"] = " ".join(lic)
        ctx["keys_txt"] = " e comandos de acesso" if k == "parking" else ""
        ctx["guarantor_name"] = d.get("g_name") or "{g_name}"
    elif kind == "works":
        ctx["price"] = _money(d.get("price"))
        ctx["price_words"] = _words(d.get("price"))
        ctx["penalty_day"] = _money(d.get("penalty_day"))
        ctx["insurance"] = _money(d.get("insurance"))
        ctx["artigo_txt"] = f", inscrito na matriz predial urbana sob o artigo {d['artigo']}" if d.get("artigo") else ""
        ctx["vat_txt"] = {"add": "a que acresce IVA à taxa legal em vigor",
                          "reverse": "sem liquidação de IVA pelo Empreiteiro, cabendo ao Dono da Obra a sua autoliquidação nos termos da alínea j) do n.º 1 "
                                     "do artigo 2.º do Código do IVA, devendo as faturas conter a menção «IVA - autoliquidação»",
                          "included": "com IVA incluído à taxa legal em vigor"}.get(d.get("vat") or "add")
        if d.get("variant") == "servicos":
            ctx["vat_txt"] = ctx["vat_txt"].replace("Empreiteiro", "Prestador").replace("Dono da Obra", "Cliente")
        ex = str(d.get("exclusions") or "").strip()
        ctx["exclusions_txt"] = f"Fica excluído do preço: {ex}." if ex else ""
        sup = d.get("supply") or "contractor"
        who = "Prestador" if d.get("variant") == "servicos" else "Empreiteiro"
        owner = "Cliente" if d.get("variant") == "servicos" else "Dono da Obra"
        ctx["supply_txt"] = {"contractor": f"Os materiais e equipamentos necessários são fornecidos pelo {who} e estão incluídos no preço.",
                             "owner": f"Os materiais são fornecidos pelo {owner}; o {who} confirma por escrito, com a antecedência necessária, as quantidades a fornecer e responde pela sua boa aplicação.",
                             "mixed": f"Os materiais são fornecidos pelo {who}, exceto os indicados como excluídos do preço, que o {owner} fornece."}[sup]
        ctx["supply_short"] = "materiais, " if sup == "contractor" else ""
        lk = d.get("c_license_kind") or "alvara"
        if lk == "none":
            ctx["license_txt"] = ("O Empreiteiro declara que os trabalhos objeto deste contrato não exigem alvará nem certificado de empreiteiro "
                                  "emitido pelo IMPIC, I.P., nos termos da Lei n.º 41/2015, de 3 de junho, e responde pela exatidão desta declaração.")
        else:
            ctx["license_txt"] = (f"O Empreiteiro declara ser titular do {'alvará' if lk == 'alvara' else 'certificado de empreiteiro'} de obras "
                                  f"particulares n.º {d.get('c_license') or '{c_license}'}, emitido pelo IMPIC, I.P. nos termos da Lei n.º 41/2015, de 3 de "
                                  "junho, válido para os trabalhos objeto deste contrato, e obriga-se a mantê-lo válido até à receção definitiva da obra.")
        rows = [r for r in (d.get("plan") or []) if str(r.get("desc") or "").strip()]
        price = _num(d.get("price")) or 0
        lines = []
        for r in rows:
            pct = _num(r.get("pct"))
            val = _num(r.get("value"))
            if val is None and pct is not None and price:
                val = round(price * pct / 100, 2)
            txt = f"- {r['desc'].strip()}: " + (f"{ct.money_pt(val)} €" if val is not None else "{plan_value}") + (f" ({str(pct).rstrip('0').rstrip('.').replace('.', ',')} % do preço)" if pct is not None else "")
            lines.append(txt)
        ctx["plan_txt"] = "\n".join(lines) or "- {plan_txt}"
    else:
        context_extra(kind, d, ctx)
    return ctx


COMPOSED = {"locado", "licenca", "renewal_txt", "first_payment", "costs_txt", "rent_month_txt", "keys_txt", "vat_txt", "exclusions_txt",
            "supply_txt", "supply_short", "license_txt", "plan_txt", "artigo_txt", "guarantor_name", "renewal_years_txt"}


def _fill(text, ctx, nums, problems, title):
    """Replaces markers. A value the form does not have yet becomes BLANK (a line to fill in by hand)."""
    def one(m):
        key = m.group(1)
        if key.startswith("c:"):
            cid = key[2:]
            if cid in nums:
                return f"{nums[cid]}.ª"
            problems.append(("clause_ref", title, cid))
            return "?"
        v = ctx.get(key)
        if key in COMPOSED:                            # a sentence the program builds (it may be empty): its own values are marked inside it
            return str(v or "")
        if v is None or str(v).strip() == "":
            return BLANK + key + BLANK
        return "\u0001" + str(v) + "\u0001"           # a filled value, shown marked in the preview
    for _ in range(3):                                 # sentences the program builds can hold markers too
        new = re.sub(r"\{([a-z_]+|c:[a-z_0-9]+)\}", one, text)
        if new == text:
            break
        text = new
    return text


def render(d, s=None):
    """The contract as data: title, opening, clauses with their numbers, signatures, and what is missing or worth a look."""
    s = s or core.get_settings()
    kind = d.get("kind") or "lease"
    ctx = context(kind, d, s)
    clauses = [c for c in (d.get("clauses") or default_clauses(kind, d)) if c.get("on") and str(c.get("title") or "").strip()]
    nums = {c["id"]: i for i, c in enumerate(clauses, start=1) if c.get("id")}
    problems = []
    comp, co_name, co_email = company_block(s)
    if kind == "lease":
        k, pur = d.get("unit_kind") or "room", d.get("purpose") or "perm"
        title = {"parking": "CONTRATO DE ARRENDAMENTO DE LUGAR DE ESTACIONAMENTO", "room": "CONTRATO DE ARRENDAMENTO DE QUARTO"}.get(k) or \
            {"perm": "CONTRATO DE ARRENDAMENTO URBANO PARA HABITAÇÃO", "temp": "CONTRATO DE ARRENDAMENTO URBANO PARA HABITAÇÃO NÃO PERMANENTE",
             "nonhab": "CONTRATO DE ARRENDAMENTO URBANO PARA FINS NÃO HABITACIONAIS"}[pur]
        if k == "room" and pur == "temp":
            title += " (HABITAÇÃO NÃO PERMANENTE)"
        t = []
        for key, label in (("t_marital", ""), ("t_nationality", "de nacionalidade ")):
            if d.get(key):
                t.append(label + d[key])
        idt = d.get("t_id_type") or "documento de identificação"
        t.append(f"titular do {idt} n.º {{t_id_number}}" + (", válido até {t_id_valid}" if d.get("t_id_valid") else ""))
        t.append("contribuinte n.º {t_tax}")
        t.append("residente em {t_address}")
        parties = [("PRIMEIRO OUTORGANTE (Senhorio)", landlord(d, comp, co_name, co_email)[0]),
                   ("SEGUNDO OUTORGANTE (Arrendatário)", "{t_name}, " + ", ".join(t))]
        if d.get("g_on"):
            parties.append(("TERCEIRO OUTORGANTE (Fiador)", "{g_name}, titular do documento de identificação n.º {g_id_number}, contribuinte n.º {g_tax}, residente em {g_address}"))
        opening = "É celebrado o presente contrato de arrendamento, que se rege pelas cláusulas seguintes e, no que nelas não estiver previsto, pelo Código Civil e pelo Novo Regime do Arrendamento Urbano (Lei n.º 6/2006, de 27 de fevereiro)."
        signers = [("O Senhorio", landlord(d, comp, co_name, co_email)[1]), ("O Arrendatário", d.get("t_name") or "")] + ([("O Fiador", d.get("g_name") or "")] if d.get("g_on") else [])
    elif kind != "works":
        title, parties, opening, signers = render_extra(kind, d, comp, co_name)
        if kind == "end":
            lp, ln, _ = landlord(d, comp, co_name, co_email)
            parties[0] = (parties[0][0], lp)
            signers[0] = (signers[0][0], ln)
    else:
        svc = d.get("variant") == "servicos"
        title = "CONTRATO DE PRESTAÇÃO DE SERVIÇOS" if svc else "CONTRATO DE EMPREITADA"
        rep = ", representada por {c_rep}" if d.get("c_rep") else ""
        parties = [("PRIMEIRO OUTORGANTE (" + ("Cliente" if svc else "Dono da Obra") + ")", comp),
                   ("SEGUNDO OUTORGANTE (" + ("Prestador" if svc else "Empreiteiro") + ")", "{c_name}, contribuinte n.º {c_tax}, com sede ou domicílio em {c_address}" + rep)]
        opening = ("É celebrado o presente contrato de prestação de serviços, que se rege pelas cláusulas seguintes e pelos artigos 1154.º e seguintes do Código Civil."
                   if svc else "É celebrado o presente contrato de empreitada, que se rege pelas cláusulas seguintes e pelos artigos 1207.º a 1230.º do Código Civil.")
        signers = [("O " + ("Cliente" if svc else "Dono da Obra"), co_name), ("O " + ("Prestador" if svc else "Empreiteiro"), d.get("c_name") or "")]
    out_parties = [(h, _fill(txt, ctx, nums, problems, h)) for h, txt in parties]
    out_clauses = []
    for i, c in enumerate(clauses, start=1):
        out_clauses.append({"n": i, "title": c["title"].strip(), "text": _fill(c.get("text") or "", ctx, nums, problems, c["title"])})
    closing = _fill(f"Feito em {{place}}, em {{sign_date}}, em {{copies}} exemplares de igual valor, ficando um com cada parte.", ctx, nums, problems, "")
    if kind == "works" and d.get("annexes"):
        closing += f"\nAnexos: {d['annexes']}."
    if kind == "lease" and d.get("furnished") and any(c["id"] == "inventario" for c in clauses):
        closing += "\nAnexo: inventário do mobiliário e equipamento."
    all_text = " ".join([x[1] for x in out_parties] + [c["text"] for c in out_clauses] + [closing])
    alias = {"deposit_words": "deposit", "rent_words": "rent", "price_words": "price", "o_pick": "o_name"}
    missing = sorted(set(alias.get(k, k) for k in re.findall(BLANK + r"([a-z_]+)" + BLANK, all_text)))
    return {"title": title, "parties": out_parties, "opening": opening, "clauses": out_clauses, "closing": closing, "signers": signers,
            "missing": missing, "warnings": warnings(kind, d), "refs": [p for p in problems if p[0] == "clause_ref"]}


def warnings(kind, d):
    """Points worth a second look before signing. They never stop the contract."""
    w = []
    if kind == "lease":
        k, pur = d.get("unit_kind") or "room", d.get("purpose") or "perm"
        rent = _num(d.get("rent")) or 0
        months = core._int(d.get("months")) or 0
        if k == "parking" and pur != "nonhab":
            w.append("w_parking_purpose")
        if pur == "perm" and k != "parking" and months and months < 12:
            w.append("w_min_year")
        if pur == "perm" and k != "parking" and d.get("renewal") == "renew" and 0 < (core._int(d.get("renew_years")) or 0) < 3:
            w.append("w_renew_3")
        if rent and (_num(d.get("deposit")) or 0) > 2 * rent + 0.005:
            w.append("w_deposit_2")
        if (core._int(d.get("advance")) or 0) > 2:
            w.append("w_advance_2")
        if pur in ("perm", "temp") and k != "parking" and not (d.get("lic_number") and d.get("ce_number")):
            w.append("w_licence")
        if pur == "temp" and not str(d.get("motive") or "").strip():
            w.append("w_motive")
    elif kind != "works":
        w += warnings_extra(kind, d)
    else:
        price = _num(d.get("price")) or 0
        if d.get("variant") != "servicos":
            if price > 20000 and (d.get("c_license_kind") == "none" or not str(d.get("c_license") or "").strip()):
                w.append("w_alvara")
            if price > 20000 and not (d.get("end") and str(d.get("description") or "").strip()):
                w.append("w_art26")
        if d.get("vat") == "reverse":
            w.append("w_reverse")
        rows = [r for r in (d.get("plan") or []) if str(r.get("desc") or "").strip()]
        tot = sum(_num(r.get("pct")) or 0 for r in rows)
        if rows and all(_num(r.get("pct")) is not None for r in rows) and abs(tot - 100) > 0.01:
            w.append("w_plan_100")
    return w


# ---------------------------------------------------------------- preview and Word
def _segments(text):
    """'a \x01b\x01 \x00c\x00' -> [('a ', ''), ('b', 'val'), ('c', 'blank')]."""
    out = []
    for part in re.split("(\u0001[^\u0001]*\u0001|\u0000[^\u0000]*\u0000)", text):
        if not part:
            continue
        if part[0] == "\u0001":
            out.append((part[1:-1], "val"))
        elif part[0] == "\u0000":
            out.append((part[1:-1], "blank"))
        else:
            out.append((part, ""))
    return out


def preview_html(r, labels=None):
    labels = labels or {}
    e = ct._esc

    def para(text, cls=""):
        html = []
        for txt, kind in _segments(text):
            if kind == "val":
                html.append(f"<mark>{e(txt)}</mark>")
            elif kind == "blank":
                html.append(f'<span class="blank" data-k="{e(txt)}" title="{e(labels.get(txt, txt))}">________</span>')
            else:
                html.append(e(txt).replace("\n", "<br>"))
        return f'<p class="{cls}">{"".join(html)}</p>'
    out = [f'<p style="text-align:center;font-weight:700;font-size:16px;margin-bottom:16px">{e(r["title"])}</p>']
    for h, txt in r["parties"]:
        out.append(para(f"{h}: {txt}."))
    out.append(para(r["opening"]))
    for c in r["clauses"]:
        out.append(f'<p class="h">Cláusula {c["n"]}.ª ({e(c["title"])})</p>')
        for ln in c["text"].split("\n"):
            if ln.strip():
                out.append(para(ln))
    out.append(para(r["closing"]))
    out.append('<table style="width:100%;margin-top:30px"><tr>' + "".join(
        f'<td style="width:{100 // len(r["signers"])}%;vertical-align:top;padding-right:10px"><p>{e(a)}</p><p style="margin-top:36px">______________________</p><p>{e(b)}</p></td>'
        for a, b in r["signers"]) + "</tr></table>")
    return "".join(out)


def build_docx(r, path, s=None):
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, Cm
    doc = docx.Document()
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(11)
    st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.line_spacing = 1.0
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(2.5), Cm(2.0)

    def write(p, text, bold=False):
        for txt, kind in _segments(text):
            if kind == "blank":
                p.add_run("______________")
                continue
            lines = txt.split("\n")
            for i, ln in enumerate(lines):
                run = p.add_run(ln)
                run.bold = bold
                if i < len(lines) - 1:
                    run.add_break()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(r["title"])
    run.bold = True
    run.font.size = Pt(14)
    p.paragraph_format.space_after = Pt(4 if r.get("title_number") else 14)
    if r.get("title_number"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run("N.º " + r["title_number"]).font.size = Pt(10)
        p.paragraph_format.space_after = Pt(14)
    for h, txt in r["parties"]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run = p.add_run(h + ": ")
        run.bold = True
        p.paragraph_format.keep_together = True
        write(p, txt + ".")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    write(p, r["opening"])
    for c in r["clauses"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(f"Cláusula {c['n']}.ª ({c['title']})")
        run.bold = True
        lines = [x for x in c["text"].split("\n") if x.strip()]
        for i, ln in enumerate(lines):
            q = doc.add_paragraph()
            q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            q.paragraph_format.keep_together = True        # never cut in the middle of a sentence
            q.paragraph_format.widow_control = True
            if ln.lstrip().startswith("- "):
                q.paragraph_format.left_indent = Cm(0.8)
            if i < len(lines) - 1:
                q.paragraph_format.keep_with_next = True
            write(q, ln)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = True               # the place and date stay with the signatures
    write(p, r["closing"])
    t = doc.add_table(rows=1, cols=len(r["signers"]))
    for cell, (who, name) in zip(t.rows[0].cells, r["signers"]):
        cell.paragraphs[0].add_run(who).bold = True
        cell.add_paragraph()
        cell.add_paragraph()
        cell.add_paragraph("_" * (34 if len(r["signers"]) == 2 else 24))
        cell.add_paragraph(name or "")
        for q in cell.paragraphs:
            q.paragraph_format.keep_with_next = True
            q.paragraph_format.keep_together = True
    try:
        if os.path.exists(ct.logo_path(s)) or (s or core.get_settings()).get("company", {}).get("name"):
            ct.apply_header(doc)
    except Exception as e:
        print("contract header:", repr(e), flush=True)
    try:
        ct.keep_clauses(doc)
    except Exception:
        pass
    doc.core_properties.title = r["title"]
    doc.save(path)


# ---------------------------------------------------------------- filing, register, library
KIND_CODE = {"lease": "ARR", "works": "EMP", "services": "PSV"}
KIND_DOC = {"lease": "contrato_arrendamento", "works": "contrato_empreitada", "services": "contrato_servicos"}


def other_party(d):
    """The name that goes in the file name and the register next to the company."""
    return d.get({"lease": "t_name", "end": "t_name", "cpcv": "o_name"}.get(d.get("kind"), "c_name"))


def tid_of(d):
    k = d.get("kind") or "lease"
    if k == "works" and d.get("variant") == "servicos":
        return "services"
    if k == "cpcv":
        return "cpcv_sell" if d.get("side") == "sell" else "cpcv_buy"
    return k


def generate(d):
    s = core.get_settings()
    kind = d.get("kind")
    if kind not in KINDS:
        raise ValueError("err_value")
    if kind == "lease" and d.get("unit_kind") == "al":
        raise ValueError("err_lease_al")
    tid = tid_of(d)
    r = render(d, s)
    pid, rid = core._int(d.get("property_id")) or None, core._int(d.get("rental_id")) or None
    con = core.db(s)
    try:
        num, year = ct.next_number(con, tid)
        if rid:
            row = con.execute("SELECT property_id FROM rentals WHERE id=?", (rid,)).fetchone()
            if not row:
                raise ValueError("err_not_found")
            pid = pid or row[0]
        p = core.get_property(con, pid) if pid else None
        if pid and not p:
            raise ValueError("err_prop_missing")
    finally:
        con.close()
    number = f"{KIND_CODE[tid]}-{num:03d}/{year}"
    r["title_number"] = number
    other = other_party(d)
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    short = KIND_SHORT[tid]
    base = core.clean_part(f"{number.replace('/', '-')} {short} {other or ''}".strip(), s.get("replace_char") or " ")
    out = core.unique_path(tmpd, base, ".docx")
    build_docx(r, out, s)
    f = {"doc_type": KIND_DOC[tid], "doc_date": d.get("sign_date") or date.today().isoformat(), "expires": "", "number": number,
         "party_name": other or "", "party_short": other or "", "note": r["title"].capitalize(), "source": "agreement"}
    doc_id, rel = None, ""
    if rid:
        res = core.file_rental_doc(out, dict(f, rental_id=rid, family="property"), force=True)
        doc_id = res["id"]
    elif p:
        res = core.file_property_doc(out, dict(f, property_id=pid), force=True)
        doc_id = res["id"]
    else:
        folder = ct.free_dir(s)
        os.makedirs(folder, exist_ok=True)
        dest = core.unique_path(folder, base, ".docx")
        shutil.move(out, dest)
        core.make_readonly(dest)
        rel = os.path.relpath(dest, core.library(s)).replace("\\", "/")
    if os.path.exists(out):
        os.remove(out)
    saved = {k: v for k, v in d.items() if k not in ("_picked",)}
    con = core.db(s)
    try:
        cid = con.execute("INSERT INTO contracts(template_id, template_name, number, year, property_id, doc_id, parties, created, user, rel_path, title, "
                          "data, rental_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                          (tid, r["title"].capitalize(), num, year, pid, doc_id, " / ".join(dict.fromkeys(n for _, n in r["signers"] if n)),
                           core.now(), core.current_user(s), rel, str(d.get("address") or "")[:200], json.dumps(saved, ensure_ascii=False), rid)).lastrowid
        if pid:
            core.plog(con, pid, "contract", {"name": r["title"].capitalize(), "number": number})
        con.commit()
    finally:
        con.close()
    return {"contract_id": cid, "id": doc_id, "number": number, "file": rel, "property_id": pid, "rental_id": rid}


def saved_data(cid):
    con = core.db()
    try:
        row = con.execute("SELECT data FROM contracts WHERE id=?", (cid,)).fetchone()
    finally:
        con.close()
    if not row or not row[0]:
        raise ValueError("err_not_found")
    return json.loads(row[0])


def prefill(kind, pid=None, rid=None, person_id=None):
    """What the program already knows: the unit and its tenant, the property, the company's e-mail."""
    s = core.get_settings()
    d = defaults(kind)
    con = core.db(s)
    try:
        r = None
        if rid:
            r = con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone()
            r = dict(r) if r else None
            if r:
                pid = pid or r.get("property_id")
                d["rental_id"] = rid
                if kind == "end":
                    d.update({k: v for k, v in (("unit_name", r.get("unit_name")), ("address", r.get("address")), ("deposit", r.get("deposit")),
                                                ("lease_date", r.get("start"))) if v})
                    if r.get("deposit"):
                        d["deposit_back"] = r.get("deposit")
                    try:
                        last = con.execute("SELECT data FROM contracts WHERE rental_id=? AND template_id='lease' ORDER BY id DESC LIMIT 1", (rid,)).fetchone()
                        if last:
                            ld = json.loads(last[0] or "{}")
                            c = con.execute("SELECT number, year, created FROM contracts WHERE rental_id=? AND template_id='lease' ORDER BY id DESC LIMIT 1", (rid,)).fetchone()
                            d["lease_number"] = f"ARR-{c[0]:03d}/{c[1]}"
                            d["lease_date"] = ld.get("sign_date") or d.get("lease_date")
                    except Exception:
                        pass
                    person_id = person_id or r.get("tenant_id")
                if kind == "lease":
                    if r.get("unit_kind") in UNIT_KINDS:
                        d["unit_kind"] = r["unit_kind"]
                    if d["unit_kind"] in ("parking", "shop", "storage"):
                        d["purpose"] = "nonhab"
                        d["renewal"] = "renew"
                        d["renew_years"] = 1
                    d.update({k: v for k, v in (("unit_name", r.get("unit_name")), ("address", r.get("address")), ("rent", r.get("rent")),
                                                ("start", r.get("start")), ("deposit", r.get("deposit")), ("due_day", r.get("due_day")))
                              if v})
                    if r.get("start") and r.get("end_date"):
                        try:
                            a, b = date.fromisoformat(r["start"]), date.fromisoformat(r["end_date"])
                            d["months"] = max(1, (b.year - a.year) * 12 + b.month - a.month + (1 if b.day >= a.day - 1 else 0))
                        except ValueError:
                            pass
                    person_id = person_id or r.get("tenant_id")
        if pid:
            p = core.get_property(con, pid)
            if p:
                d["property_id"] = pid
                d["address"] = d.get("address") or p.get("address") or ""
                d["municipality"] = p.get("place") or ""
                d["court"] = p.get("place") or ""
                d["place"] = p.get("place") or ""
                d["artigo"] = p.get("artigo") or ""
                d["descricao"] = p.get("descricao") or ""
                for k in ("parish", "registry", "lic_number", "lic_date", "ce_number", "ce_class", "fracao"):
                    if p.get(k) and not d.get(k):
                        d[k] = p[k]
                if kind == "cpcv":
                    buying = p.get("business") == "hold" or (p.get("stage") or "") in ("analise", "aquisicao")
                    d["side"] = "buy" if buying else "sell"
                    price = core._num(p.get("buy_price") if buying else (p.get("sale_price") or p.get("target_price")))
                    if price:
                        d["price"] = "%.2f" % price
                    ppl = core.process_people(con, pid)
                    want = ("owner", "seller") if buying else ("buyer", "client")
                    c = next((x for x in ppl if x["role"] in want), None)
                    person_id = person_id or (c["id"] if c else None)
                    m = next((x for x in ppl if x["role"] == "mediator"), None)
                    if m:
                        d["mediator"] = m.get("name") or ""
                if kind == "works":
                    ppl = core.process_people(con, pid)
                    c = next((x for x in ppl if x["role"] == "contractor"), None)
                    person_id = person_id or (c["id"] if c else None)
                    fin_works = core._num(p.get("works_budget"))
                    if fin_works:
                        d["price"] = "%.2f" % fin_works
        if person_id:
            x = con.execute("SELECT * FROM people WHERE id=?", (person_id,)).fetchone()
            if x:
                d.update(person_fields(dict(x), {"lease": "t_", "end": "t_", "cpcv": "o_"}.get(kind, "c_")))
    finally:
        con.close()
    co = s.get("company") or {}
    d["court"] = d.get("court") or (co.get("city") or "")
    d["place"] = d.get("place") or (co.get("city") or "")
    d["clauses"] = default_clauses(kind, d)
    return d


def person_fields(x, prefix):
    if prefix == "o_":
        return {"o_person": x["id"], "o_name": x.get("name") or "", "o_tax": x.get("tax") or "", "o_address": x.get("address") or "",
                "o_email": x.get("email") or "", "o_marital": x.get("marital") or "", "o_nationality": x.get("nationality") or "",
                "o_id_type": x.get("id_type") or "", "o_id_number": x.get("id_number") or ""}
    if prefix == "t_":
        return {"t_person": x["id"], "t_name": x.get("name") or "", "t_tax": x.get("tax") or "", "t_address": x.get("address") or "",
                "t_email": x.get("email") or "", "t_marital": x.get("marital") or "", "t_nationality": x.get("nationality") or "",
                "t_id_type": x.get("id_type") or "", "t_id_number": x.get("id_number") or "", "t_id_valid": x.get("id_valid") or ""}
    return {"c_person": x["id"], "c_name": x.get("name") or "", "c_tax": x.get("tax") or "", "c_address": x.get("address") or "",
            "c_email": x.get("email") or ""}


def library(s=None):
    return [c for c in ((s or core.get_settings()).get("clause_library") or []) if isinstance(c, dict)]


def library_add(kind, title, text):
    title, text = str(title or "").strip()[:120], str(text or "").strip()[:6000]
    if not title or not text or kind not in KINDS:
        raise ValueError("err_value")
    s = core.get_settings()
    lib = library(s)
    lib = [c for c in lib if not (c.get("kind") == kind and core.plain(c.get("title")) == core.plain(title))]
    lib.append({"id": "lib_" + re.sub(r"[^a-z0-9]+", "_", core.plain(title))[:30], "kind": kind, "title": title, "text": text})
    s["clause_library"] = lib
    core.save_settings(s)
    return lib


def library_remove(lid):
    s = core.get_settings()
    s["clause_library"] = [c for c in library(s) if c.get("id") != lid]
    core.save_settings(s)
    return s["clause_library"]


def spec(lang="pt"):
    L = "pt" if lang != "en" else "en"
    form = lambda F: [{"sec": sec, "name": SEC_NAMES[L].get(sec, sec),
                       "fields": [{"key": k, "label": pt if L == "pt" else en, "type": ty,
                                   "options": [{"v": o, "t": OPT_NAMES[L].get(o, LICENSE_NAMES.get(o, o))} for o in ex] if isinstance(ex, list) else [],
                                   **({kk: vv for kk, vv in ex.items()} if isinstance(ex, dict) else {})}
                                  for k, pt, en, ty, ex in fields]}
                      for sec, fields in F]
    return dict({k: form(F) for k, F in FORMS.items()}, unit_kinds=UNIT_KINDS)


# ================================================================ V1.2: promissory contract (CPCV) and lease termination
SIDES = ["buy", "sell"]
OPT_NAMES["pt"].update({"buy": "Compra (a empresa compra)", "sell": "Venda (a empresa vende)", "free": "Livre de ónus e encargos",
                        "mortgage": "Com hipoteca a cancelar na escritura", "seller": "Vendedor", "buyer": "Comprador",
                        "transfer": "Transferência bancária", "cheque": "Cheque bancário", "good": "Em bom estado", "damage": "Com danos (ver observações)"})
OPT_NAMES["en"].update({"buy": "Purchase (the company buys)", "sell": "Sale (the company sells)", "free": "Free of charges",
                        "mortgage": "With a mortgage cancelled at the deed", "seller": "Seller", "buyer": "Buyer",
                        "transfer": "Bank transfer", "cheque": "Bank cheque", "good": "In good condition", "damage": "With damage (see notes)"})
SEC_NAMES["pt"].update({"cpcv_h_kind": "Negócio", "cpcv_h_other": "Outra parte", "cpcv_h_place": "Imóvel", "cpcv_h_money": "Preço e sinal",
                        "cpcv_h_deed": "Escritura e condições", "end_h_lease": "Contrato que termina", "end_h_out": "Saída e acertos"})
SEC_NAMES["en"].update({"cpcv_h_kind": "Deal", "cpcv_h_other": "Other party", "cpcv_h_place": "Property", "cpcv_h_money": "Price and deposit",
                        "cpcv_h_deed": "Deed and conditions", "end_h_lease": "Lease being ended", "end_h_out": "Move-out and settlement"})

_PERSON = lambda p, who_pt, who_en: [
    (p + "pick", who_pt, who_en, "person", {"prefix": p}),
    (p + "name", "Nome ou firma", "Name or company", "text", {}), (p + "tax", "NIF ou NIPC", "Tax number", "text", {}),
    (p + "marital", "Estado civil e regime de bens", "Marital status and property regime", "text", {}),
    (p + "nationality", "Nacionalidade", "Nationality", "text", {}), (p + "id_type", "Documento de identificação", "Identity document", "text", {}),
    (p + "id_number", "N.º do documento", "Document number", "text", {}), (p + "address", "Morada ou sede", "Address or head office", "text", {}),
    (p + "rep", "Representado por (empresa)", "Represented by (company)", "text", {}), (p + "email", "E-mail", "E-mail", "text", {}),
]
_PLACE = [
    ("address", "Morada", "Address", "text", {}), ("fracao", "Fração ou andar", "Unit or floor", "text", {}),
    ("parish", "Freguesia", "Parish", "text", {}), ("municipality", "Concelho", "Municipality", "text", {}),
    ("artigo", "Artigo matricial", "Tax article", "text", {}), ("descricao", "Descrição predial n.º", "Land registry number", "text", {}),
    ("registry", "Conservatória do Registo Predial de", "Land registry office of", "text", {}),
    ("lic_number", "Licença de utilização n.º", "Use licence number", "text", {}), ("lic_date", "Data da licença", "Licence date", "date", {}),
    ("lic_entity", "Emitida por", "Issued by", "text", {}),
    ("ce_number", "Certificado energético n.º", "Energy certificate number", "text", {}), ("ce_class", "Classe energética", "Energy class", "text", {}),
]
_SIGN = ("lease_h_sign", [
    ("place", "Local de assinatura", "Place of signing", "text", {}), ("sign_date", "Data de assinatura", "Date of signing", "date", {}),
    ("court", "Tribunal da comarca de", "Court district of", "text", {}), ("copies", "N.º de exemplares", "Number of copies", "int", {}),
])
CPCV_FORM = [
    ("cpcv_h_kind", [("side", "A empresa", "The company", "select", SIDES)]),
    ("cpcv_h_other", _PERSON("o_", "Outra parte", "Other party") + [
        ("o_spouse", "Cônjuge que também assina (se casado em comunhão)", "Spouse who also signs (if married in community)", "text", {})]),
    ("cpcv_h_place", _PLACE + [("burden", "Ónus", "Charges", "select", ["free", "mortgage"]),
                               ("mortgage_bank", "Banco credor da hipoteca", "Mortgage bank", "text", {"show": "burden=mortgage"})]),
    ("cpcv_h_money", [
        ("price", "Preço (€)", "Price (€)", "money", {}), ("deposit", "Sinal (€)", "Deposit (€)", "money", {}),
        ("deposit_means", "Meio de pagamento do sinal", "Deposit paid by", "select", ["transfer", "cheque"]),
        ("deposit_ref", "Referência (n.º do cheque ou data da transferência)", "Reference (cheque number or transfer date)", "text", {}),
        ("boost", "Reforço do sinal (€)", "Extra deposit (€)", "money", {}), ("boost_date", "Data do reforço", "Extra deposit date", "date", {"hide": "boost="}),
        ("iban", "IBAN do vendedor", "Seller's IBAN", "text", {}),
    ]),
    ("cpcv_h_deed", [
        ("deed_by", "Escritura até", "Deed by", "date", {}), ("deed_who", "Marca a escritura", "Who books the deed", "select", ["buyer", "seller"]),
        ("deed_notice", "Aviso da data (dias)", "Notice of the date (days)", "int", {}),
        ("loan", "O comprador depende de crédito bancário", "The buyer depends on a bank loan", "check", {}),
        ("loan_days", "Prazo para obter o crédito (dias)", "Days to obtain the loan", "int", {"show": "loan"}),
        ("access", "O comprador pode visitar com técnicos antes da escritura", "The buyer may visit with technicians before the deed", "check", {}),
        ("specific", "Manter a execução específica (art. 830.º CC)", "Keep specific performance (CC art. 830)", "check", {}),
        ("mediator", "Mediadora imobiliária (nome)", "Estate agency (name)", "text", {}), ("mediator_ami", "Licença AMI n.º", "AMI licence number", "text", {}),
    ]),
    _SIGN,
]
END_FORM = [
    ("lease_h_tenant", [
        ("t_pick", "Arrendatário", "Tenant", "person", {"prefix": "t_"}),
        ("t_name", "Nome", "Name", "text", {}), ("t_tax", "NIF", "Tax number", "text", {}),
        ("t_id_number", "N.º do documento", "Document number", "text", {}), ("t_address", "Morada nova", "New address", "text", {}),
        ("t_email", "E-mail", "E-mail", "text", {}),
    ]),
    ("end_h_lease", [
        ("unit_name", "Designação (Quarto 2, Lugar 14, 1.º Esq.)", "Name (Room 2, Space 14, 1st left)", "text", {}),
        ("address", "Morada", "Address", "text", {}), ("lease_date", "Data do contrato de arrendamento", "Date of the lease", "date", {}),
        ("lease_number", "N.º do contrato", "Lease number", "text", {}),
    ]),
    ("end_h_out", [
        ("end_date", "Fim do contrato e entrega das chaves", "End of the lease and keys returned", "date", {}),
        ("paid_until", "Renda paga até (mês)", "Rent paid up to (month)", "text", {}),
        ("debt", "Valor em dívida pelo arrendatário (€)", "Amount owed by the tenant (€)", "money", {}),
        ("deposit", "Caução recebida (€)", "Deposit received (€)", "money", {}),
        ("deposit_back", "Caução a devolver (€)", "Deposit to return (€)", "money", {}),
        ("deposit_days", "Devolver em (dias)", "Return within (days)", "int", {}),
        ("state", "Estado do locado", "Condition of the property", "select", ["good", "damage"]),
        ("notes", "Observações (danos, leituras dos contadores)", "Notes (damage, meter readings)", "long", {}),
    ]),
    _SIGN,
]
CPCV_DEFAULTS = {"side": "buy", "burden": "free", "deposit_means": "transfer", "deed_who": "buyer", "deed_notice": 10, "loan_days": 45, "copies": 2}
END_DEFAULTS = {"state": "good", "deposit_days": 15, "copies": 2}
FORMS = {"lease": LEASE_FORM, "works": WORKS_FORM, "cpcv": CPCV_FORM, "end": END_FORM}
DEFAULTS = {"lease": LEASE_DEFAULTS, "works": WORKS_DEFAULTS, "cpcv": CPCV_DEFAULTS, "end": END_DEFAULTS}
KIND_CODE.update({"cpcv_buy": "CPC", "cpcv_sell": "CPV", "end": "REV"})
KIND_DOC.update({"cpcv_buy": "cpcv_compra", "cpcv_sell": "cpcv", "end": "revogacao_arrendamento"})
KIND_SHORT = {"lease": "Contrato de arrendamento", "works": "Contrato de empreitada", "services": "Contrato de prestação de serviços",
              "cpcv_buy": "CPCV de compra", "cpcv_sell": "CPCV de venda", "end": "Revogação do arrendamento"}
KINDS = tuple(FORMS)
CLAUSE_FNS = {"cpcv": lambda d: cpcv_clauses(d), "end": lambda d: end_clauses(d)}


def cpcv_clauses(d):
    buy = (d.get("side") or "buy") == "buy"
    return [
        ("objeto", "Objeto", "O Promitente Vendedor é dono e legítimo possuidor {imovel}, e promete vendê-lo ao Promitente Comprador, que promete "
         "comprá-lo, {burden_txt}.", True),
        ("licenca", "Licença e documentos", "O imóvel dispõe da licença de utilização n.º {lic_number}, emitida em {lic_date} pela {lic_entity}, e do "
         "certificado energético n.º {ce_number}, classe {ce_class}. O Promitente Vendedor entrega na escritura a caderneta predial, a certidão do registo "
         "predial, a ficha técnica da habitação quando exigível, o certificado energético e a declaração de inexistência de dívidas ao condomínio.", True),
        ("preco", "Preço", "O preço da compra e venda é de {price} € ({price_words}), pago da seguinte forma:\n{pay_txt}", True),
        ("sinal", "Sinal", "A quantia entregue nesta data é paga a título de sinal e princípio de pagamento, por {deposit_means_txt}{deposit_ref_txt}, "
         "e o Promitente Vendedor dá dela a respetiva quitação com a assinatura deste contrato. Os meios de pagamento ficam identificados para os efeitos "
         "da Lei n.º 83/2017, de 18 de agosto.", True),
        ("escritura", "Escritura", "A escritura de compra e venda, ou documento particular autenticado, é celebrada até {deed_by}, em data, hora e local "
         "marcados pelo {deed_who_txt}, que avisa o outro por escrito com a antecedência mínima de {deed_notice} dias. O Promitente Vendedor entrega os "
         "documentos necessários à marcação até 15 dias antes da data limite.", True),
        ("credito", "Crédito bancário", "A compra depende da aprovação de crédito bancário ao Promitente Comprador. Se o crédito for recusado no prazo de "
         "{loan_days} dias a contar desta data, e o Promitente Comprador o comprovar por escrito nesse prazo, qualquer das partes pode resolver este "
         "contrato e o sinal é devolvido em singelo no prazo de 10 dias, sem outra indemnização.", bool(d.get("loan"))),
        ("acesso", "Visitas técnicas", "Até à escritura, o Promitente Comprador pode visitar o imóvel com arquitetos, engenheiros e empreiteiros, para "
         "preparar projetos e orçamentos, mediante marcação prévia com o Promitente Vendedor. Estas visitas não implicam a entrega do imóvel.", bool(d.get("access"))),
        ("entrega", "Entrega do imóvel", "O imóvel é entregue na data da escritura, livre de pessoas e bens, com todas as chaves, e no estado em que se "
         "encontra nesta data, que o Promitente Comprador declara conhecer. Até à escritura, o Promitente Vendedor suporta os encargos do imóvel e o "
         "risco da sua perda ou deterioração.", True),
        ("incumprimento", "Incumprimento", "Se o Promitente Comprador não cumprir, o Promitente Vendedor pode fazer suas as quantias recebidas. Se o "
         "incumprimento for do Promitente Vendedor, o Promitente Comprador pode exigir a devolução em dobro das quantias entregues, nos termos do artigo "
         "442.º do Código Civil. {specific_txt}", True),
        ("mediacao", "Mediação imobiliária", "O negócio foi promovido pela mediadora {mediator}, titular da licença AMI n.º {mediator_ami}, cuja "
         "remuneração é paga por quem com ela contratou, nos termos do respetivo contrato de mediação.", bool(d.get("mediator"))),
        ("despesas", "Despesas", "O IMT, o imposto do selo da aquisição, a escritura e os registos são pagos pelo Promitente Comprador. O cancelamento "
         "de ónus e encargos, as certidões e a licença de utilização são da responsabilidade do Promitente Vendedor.", True),
        ("formalidades", "Formalidades", "As assinaturas deste contrato são reconhecidas presencialmente e o notário, advogado ou solicitador que as "
         "reconhece certifica a existência da licença de utilização, nos termos do n.º 3 do artigo 410.º do Código Civil. As partes não podem invocar a "
         "falta destas formalidades se a ela tiverem dado causa.", True),
        ("cessao", "Cessão da posição contratual", "O Promitente Comprador pode ceder a sua posição neste contrato a terceiro, comunicando-o por escrito "
         "ao Promitente Vendedor com a antecedência mínima de 10 dias em relação à escritura.", buy),
        ("comunicacoes", "Comunicações", "As comunicações fazem-se por escrito para as moradas e endereços de correio eletrónico indicados neste "
         "contrato: empresa {co_email}; outra parte {o_email}.", True),
        ("dados", "Dados pessoais", "As partes tratam os dados pessoais trocados apenas para a execução deste contrato e o cumprimento das obrigações "
         "legais, incluindo as de prevenção do branqueamento de capitais, nos termos do Regulamento Geral sobre a Proteção de Dados.", True),
        ("foro", "Lei e foro", "Este contrato rege-se pela lei portuguesa. Para os litígios dele emergentes é competente o tribunal da comarca de {court}.", True),
    ]


def end_clauses(d):
    return [
        ("revogacao", "Revogação", "As partes revogam por acordo, nos termos do artigo 1082.º do Código Civil, o contrato de arrendamento {lease_txt} "
         "relativo {locado_end}, que cessa os seus efeitos em {end_date}.", True),
        ("entrega", "Entrega do locado", "Nessa data o Arrendatário entrega o locado livre de pessoas e bens que não pertençam ao Senhorio, com todas as "
         "chaves e comandos. {state_txt}", True),
        ("rendas", "Rendas e encargos", "A renda está paga até {paid_until}. {debt_txt}", True),
        ("caucao", "Caução", "{deposit_txt}", True),
        ("contadores", "Contratos de fornecimento", "O Arrendatário cancela ou transfere os contratos de água, eletricidade, gás e comunicações que "
         "estejam em seu nome, com efeitos até à data da entrega, e paga os consumos até essa data.", True),
        ("quitacao", "Quitação", "Cumprido o disposto neste acordo, as partes dão-se mútua quitação de tudo o que respeita ao contrato de arrendamento, "
         "nada mais tendo a exigir uma da outra a esse título.", True),
        ("fiscal", "Comunicação às Finanças", "O Senhorio comunica a cessação do contrato à Autoridade Tributária e Aduaneira.", True),
        ("foro", "Lei e foro", "Para os litígios emergentes deste acordo é competente o tribunal da comarca de {court}.", True),
    ]


def _imovel(d):
    where = ", ".join(x for x in (d.get("address"), d.get("fracao"), f"freguesia de {d['parish']}" if d.get("parish") else "",
                                  f"concelho de {d['municipality']}" if d.get("municipality") else "") if x)
    mat = f"inscrito na matriz predial urbana sob o artigo {d.get('artigo') or '{artigo}'}"
    reg = f"descrito na Conservatória do Registo Predial de {d.get('registry') or '{registry}'} sob o n.º {d.get('descricao') or '{descricao}'}"
    return f"do imóvel sito em {where or '{address}'}, {mat} e {reg}"


def context_extra(kind, d, ctx):
    if kind == "cpcv":
        price, dep, boost = _num(d.get("price")), _num(d.get("deposit")), _num(d.get("boost")) or 0
        ctx.update(price=_money(d.get("price")), price_words=_words(d.get("price")), deposit=_money(d.get("deposit")))
        ctx["imovel"] = _imovel(d)
        ctx["burden_txt"] = ("livre de quaisquer ónus, encargos ou responsabilidades" if (d.get("burden") or "free") == "free" else
                             "obrigando-se o Promitente Vendedor a cancelar, com o produto da venda e no ato da escritura, a hipoteca registada a favor "
                             f"do {d.get('mortgage_bank') or '{mortgage_bank}'}, de modo que o imóvel seja transmitido livre de ónus e encargos")
        lines = ["- Na data da assinatura deste contrato, a título de sinal: " + (f"{ct.money_pt(dep)} €" if dep is not None else "{deposit} €") + ";"]
        if boost:
            lines.append(f"- Em {ct.fmt_date(d['boost_date']) if d.get('boost_date') else '{boost_date}'}, a título de reforço do sinal: {ct.money_pt(boost)} €;")
        rest = (price - (dep or 0) - boost) if price is not None else None
        lines.append("- No ato da escritura, o remanescente: " + (f"{ct.money_pt(rest)} €" if rest is not None else "{price}") + ".")
        if d.get("iban"):
            lines.append(f"Os pagamentos fazem-se por transferência para a conta com o IBAN {d['iban']} ou por cheque bancário.")
        ctx["pay_txt"] = "\n".join(lines)
        ctx["deposit_means_txt"] = "transferência bancária" if (d.get("deposit_means") or "transfer") == "transfer" else "cheque bancário"
        ctx["deposit_ref_txt"] = f" ({d['deposit_ref']})" if d.get("deposit_ref") else ""
        ctx["deed_who_txt"] = "Promitente Comprador" if (d.get("deed_who") or "buyer") == "buyer" else "Promitente Vendedor"
        ctx["specific_txt"] = ("As partes mantêm, apesar do sinal, o direito à execução específica deste contrato, nos termos do artigo 830.º do Código Civil."
                               if d.get("specific") else "As partes afastam a execução específica deste contrato.")
    elif kind == "end":
        ctx["lease_txt"] = ("celebrado em " + ct.fmt_date(d["lease_date"]) if d.get("lease_date") else "celebrado em {lease_date}") + \
                           (f", com o n.º {d['lease_number']}," if d.get("lease_number") else "")
        ctx["locado_end"] = ("ao locado designado por " + d["unit_name"] + ", sito em " if d.get("unit_name") else "ao locado sito em ") + (d.get("address") or "{address}")
        ctx["state_txt"] = ("As partes verificaram o locado em conjunto e o Senhorio declara recebê-lo em bom estado, ressalvado o desgaste normal."
                            if (d.get("state") or "good") == "good" else
                            "As partes verificaram o locado em conjunto e registaram o seguinte: {notes}.")
        debt = _num(d.get("debt")) or 0
        ctx["debt_txt"] = (f"O Arrendatário deve ao Senhorio {ct.money_pt(debt)} € ({ct.euros_words(debt)}), que paga até à data da entrega."
                           if debt else "O Arrendatário nada deve ao Senhorio a título de rendas.")
        dep, back = _num(d.get("deposit")), _num(d.get("deposit_back"))
        if not dep:
            ctx["deposit_txt"] = "Não foi prestada caução."
        else:
            back = dep if back is None else back
            kept = round(dep - back, 2)
            ctx["deposit_txt"] = (f"Da caução de {ct.money_pt(dep)} €, o Senhorio devolve {ct.money_pt(back)} € ({ct.euros_words(back)}) no prazo de "
                                  f"{d.get('deposit_days') or '{deposit_days}'} dias após a entrega do locado"
                                  + (f", retendo {ct.money_pt(kept)} € pelos valores indicados neste acordo." if kept > 0 else "."))
        if d.get("notes") and (d.get("state") or "good") == "good":
            ctx["state_txt"] += " Observações: {notes}."
    return ctx


COMPOSED |= {"imovel", "burden_txt", "pay_txt", "deposit_means_txt", "deposit_ref_txt", "deed_who_txt", "specific_txt", "lease_txt",
             "locado_end", "state_txt", "debt_txt", "deposit_txt"}


def render_extra(kind, d, comp, co_name):
    def person(p):
        bits = [x for x in (d.get(p + "marital"), ("de nacionalidade " + d[p + "nationality"]) if d.get(p + "nationality") else "") if x]
        bits.append(f"titular do {d.get(p + 'id_type') or 'documento de identificação'} n.º {{{p}id_number}}")
        bits.append(f"contribuinte n.º {{{p}tax}}")
        bits.append(f"com morada em {{{p}address}}")
        if d.get(p + "rep"):
            bits.append(f"representada por {{{p}rep}}")
        return f"{{{p}name}}, " + ", ".join(bits)
    if kind == "cpcv":
        buy = (d.get("side") or "buy") == "buy"
        other = person("o_") + (f", casado(a) com {d['o_spouse']}, que também outorga" if d.get("o_spouse") else "")
        parties = [("PRIMEIRO OUTORGANTE (Promitente Vendedor)", other if buy else comp),
                   ("SEGUNDO OUTORGANTE (Promitente Comprador)", comp if buy else other)]
        on = d.get("o_name") or ""
        signers = [("O Promitente Vendedor", on), ("O Promitente Comprador", co_name)] if buy else [("O Promitente Vendedor", co_name), ("O Promitente Comprador", on)]
        if d.get("o_spouse"):
            signers.append(("O Cônjuge", d["o_spouse"]))
        return ("CONTRATO-PROMESSA DE COMPRA E VENDA", parties,
                "É celebrado o presente contrato-promessa de compra e venda, que se rege pelas cláusulas seguintes e pelos artigos 410.º e seguintes do Código Civil.",
                signers)
    parties = [("PRIMEIRO OUTORGANTE (Senhorio)", comp), ("SEGUNDO OUTORGANTE (Arrendatário)", "{t_name}, titular do documento de identificação n.º {t_id_number}, contribuinte n.º {t_tax}, com morada em {t_address}")]
    return ("ACORDO DE REVOGAÇÃO DO CONTRATO DE ARRENDAMENTO", parties,
            "É celebrado o presente acordo de revogação, nos termos do artigo 1082.º do Código Civil, que se rege pelas cláusulas seguintes.",
            [("O Senhorio", co_name), ("O Arrendatário", d.get("t_name") or "")])


def warnings_extra(kind, d):
    w = []
    if kind == "cpcv":
        price, dep = _num(d.get("price")) or 0, _num(d.get("deposit")) or 0
        if not d.get("lic_number"):
            w.append("w_cpcv_licence")
        w.append("w_cpcv_410")
        if price and dep + (_num(d.get("boost")) or 0) > price:
            w.append("w_cpcv_over")
        if d.get("o_marital") and "casad" in core.plain(d.get("o_marital")) and not d.get("o_spouse") and d.get("side", "buy") == "buy":
            w.append("w_cpcv_spouse")
    elif kind == "end":
        dep, back = _num(d.get("deposit")), _num(d.get("deposit_back"))
        if dep and back is not None and back > dep:
            w.append("w_end_back")
    return w



_base_cpcv_clauses = cpcv_clauses
_base_render_extra = render_extra
_base_warnings_extra = warnings_extra

# ================================================================ Property Archive: the agency writes the contracts between its clients
# The owner lets or sells, the client buys or rents, the agency is the mediator (and the manager of managed rentals).
SEC_NAMES["pt"].update({"pa_owner": "Proprietário (senhorio ou vendedor)", "pa_seller": "Promitente vendedor", "pa_buyer": "Promitente comprador",
                        "pa_transferor": "Trespassante", "pa_transferee": "Trespassário", "pa_shop": "Estabelecimento", "pa_mgmt": "Gestão",
                        "pa_landlord": "Senhorio", "pa_kind": "Contrato"})
SEC_NAMES["en"].update({"pa_owner": "Owner (landlord or seller)", "pa_seller": "Seller", "pa_buyer": "Buyer", "pa_transferor": "Transferor",
                        "pa_transferee": "Transferee", "pa_shop": "Business", "pa_mgmt": "Management", "pa_landlord": "Landlord", "pa_kind": "Contract"})
OPT_NAMES["pt"].update({"promessa": "Contrato-promessa de trespasse", "definitivo": "Contrato de trespasse", "pct": "Percentagem da renda", "fixed": "Valor fixo mensal"})
OPT_NAMES["en"].update({"promessa": "Promissory business transfer", "definitivo": "Business transfer", "pct": "Percentage of the rent", "fixed": "Fixed monthly amount"})

_SPOUSE = lambda p: [(p + "spouse", "Cônjuge que também assina (se casado em comunhão)", "Spouse who also signs (if married in community)", "text", {})]
_sec = lambda F, name: next(fs for n, fs in F if n == name)

PA_LEASE_FORM = [LEASE_FORM[0], ("pa_landlord", _PERSON("a_", "Senhorio", "Landlord") + _SPOUSE("a_"))] + LEASE_FORM[1:]
_sec(PA_LEASE_FORM, "lease_h_money").append(("managed", "A renda é paga à mediadora, que gere o arrendamento", "Rent is paid to the agency, which manages the lease", "check", {}))
PA_END_FORM = [("pa_landlord", _PERSON("a_", "Senhorio", "Landlord"))] + END_FORM
PA_CPCV_FORM = [
    ("pa_seller", _PERSON("a_", "Promitente vendedor", "Seller") + _SPOUSE("a_")),
    ("pa_buyer", _PERSON("b_", "Promitente comprador", "Buyer") + _SPOUSE("b_")),
    ("cpcv_h_place", _sec(CPCV_FORM, "cpcv_h_place")),
    ("cpcv_h_money", _sec(CPCV_FORM, "cpcv_h_money")),
    ("cpcv_h_deed", [f for f in _sec(CPCV_FORM, "cpcv_h_deed") if f[0] not in ("mediator", "mediator_ami")] +
     [("mediation", "Negócio promovido pela mediadora (cláusula de mediação)", "Deal brought by the agency (mediation clause)", "check", {}),
      ("fee_by", "Comissão paga por", "Commission paid by", "select", ["seller", "buyer"], )]),
    _SIGN,
]
PA_GESTAO_FORM = [
    ("pa_owner", _PERSON("a_", "Proprietário", "Owner")),
    ("lease_h_place", [("unit_name", "Designação (1.º Esq., Loja A)", "Name (1st left, Shop A)", "text", {}), ("address", "Morada", "Address", "text", {}),
                       ("municipality", "Concelho", "Municipality", "text", {}), ("artigo", "Artigo matricial", "Tax article", "text", {})]),
    ("pa_mgmt", [
        ("start", "Início", "Start", "date", {}), ("months", "Duração (meses)", "Length (months)", "int", {}),
        ("notice_days", "Aviso para terminar (dias)", "Notice to end (days)", "int", {}),
        ("find_tenant", "Inclui procurar e selecionar o arrendatário", "Includes finding and screening the tenant", "check", {}),
        ("fee_kind", "Honorários", "Fee", "select", ["pct", "fixed"]), ("fee_value", "Valor (% ou €)", "Value (% or €)", "money", {}),
        ("fee_vat", "IVA dos honorários (%)", "VAT on the fee (%)", "int", {}),
        ("transfer_days", "Transferir a renda ao proprietário em (dias)", "Transfer the rent to the owner within (days)", "int", {}),
        ("owner_iban", "IBAN do proprietário", "Owner's IBAN", "text", {}),
        ("repair_limit", "Reparações sem autorização até (€)", "Repairs without approval up to (€)", "money", {}),
        ("report", "Relatório ao proprietário", "Report to the owner", "select", ["monthly", "quarterly"]),
    ]),
    _SIGN,
]
OPT_NAMES["pt"].update({"monthly": "Mensal", "quarterly": "Trimestral"})
OPT_NAMES["en"].update({"monthly": "Monthly", "quarterly": "Quarterly"})
PA_TRESPASSE_FORM = [
    ("pa_kind", [("variant", "Tipo de contrato", "Kind of contract", "select", ["promessa", "definitivo"])]),
    ("pa_transferor", _PERSON("a_", "Trespassante", "Transferor") + _SPOUSE("a_")),
    ("pa_transferee", _PERSON("b_", "Trespassário", "Transferee")),
    ("pa_shop", [
        ("shop_name", "Nome do estabelecimento", "Name of the business", "text", {}), ("activity", "Atividade (CAE)", "Business (CAE)", "text", {}),
        ("address", "Morada", "Address", "text", {}), ("municipality", "Concelho", "Municipality", "text", {}),
        ("artigo", "Artigo matricial", "Tax article", "text", {}),
        ("lic_number", "Licença ou registo da atividade", "Business licence or registration", "text", {}),
        ("landlord", "Senhorio do imóvel (se arrendado)", "Landlord of the premises (if rented)", "text", {}),
        ("lease_date", "Data do contrato de arrendamento", "Date of the lease", "date", {"hide": "landlord="}),
        ("rent", "Renda atual (€)", "Current rent (€)", "money", {"hide": "landlord="}),
        ("staff", "N.º de trabalhadores", "Number of employees", "int", {}),
        ("noncompete_years", "Não concorrência (anos)", "Non-compete (years)", "int", {}),
        ("noncompete_km", "Raio da não concorrência (km)", "Non-compete radius (km)", "int", {}),
    ]),
    ("cpcv_h_money", [
        ("price", "Preço (€)", "Price (€)", "money", {}),
        ("deposit", "Sinal (€)", "Deposit (€)", "money", {"show": "variant=promessa"}),
        ("deposit_means", "Meio de pagamento", "Paid by", "select", ["transfer", "cheque"]),
        ("deposit_ref", "Referência do pagamento", "Payment reference", "text", {}),
        ("deed_by", "Contrato definitivo até", "Final contract by", "date", {"show": "variant=promessa"}),
        ("handover", "Entrega do estabelecimento", "Handover of the business", "date", {}),
        ("mediation", "Negócio promovido pela mediadora (cláusula de mediação)", "Deal brought by the agency (mediation clause)", "check", {}),
        ("fee_by", "Comissão paga por", "Commission paid by", "select", ["seller", "buyer"]),
    ]),
    _SIGN,
]
FORMS = {"lease": PA_LEASE_FORM, "end": PA_END_FORM, "cpcv": PA_CPCV_FORM, "gestao": PA_GESTAO_FORM, "trespasse": PA_TRESPASSE_FORM}
DEFAULTS = {"lease": LEASE_DEFAULTS, "end": END_DEFAULTS, "cpcv": dict(CPCV_DEFAULTS, mediation=True, fee_by="seller"),
            "gestao": {"months": 12, "notice_days": 90, "fee_kind": "pct", "fee_value": "10", "fee_vat": 23, "transfer_days": 8, "repair_limit": "150",
                       "report": "monthly", "find_tenant": True, "copies": 2},
            "trespasse": {"variant": "promessa", "deposit_means": "transfer", "noncompete_years": 3, "noncompete_km": 5, "mediation": True,
                          "fee_by": "seller", "copies": 2}}
KINDS = tuple(FORMS)
KIND_CODE.update({"cpcv": "CPV", "gestao": "GES", "trespasse_p": "PTR", "trespasse_d": "TRP"})
KIND_DOC.update({"cpcv": "cpcv", "gestao": "contrato_gestao", "trespasse_p": "promessa_trespasse", "trespasse_d": "contrato_trespasse"})
KIND_SHORT.update({"cpcv": "CPCV", "gestao": "Contrato de gestão", "trespasse_p": "Promessa de trespasse", "trespasse_d": "Contrato de trespasse"})


def tid_of(d):
    k = d.get("kind") or "lease"
    if k == "trespasse":
        return "trespasse_d" if d.get("variant") == "definitivo" else "trespasse_p"
    return k


def other_party(d):
    k = d.get("kind")
    a, b = d.get("a_name") or "", d.get("t_name" if k in ("lease", "end") else "b_name") or ""
    return " - ".join(x for x in ((a, b) if k != "gestao" else (a,)) if x)


def person_text(d, p):
    bits = [x for x in (d.get(p + "marital"), ("de nacionalidade " + d[p + "nationality"]) if d.get(p + "nationality") else "") if x]
    bits.append(f"titular do {d.get(p + 'id_type') or 'documento de identificação'} n.º {{{p}id_number}}")
    bits.append(f"contribuinte n.º {{{p}tax}}")
    bits.append(f"com morada em {{{p}address}}")
    if d.get(p + "rep"):
        bits.append(f"representada por {{{p}rep}}")
    txt = f"{{{p}name}}, " + ", ".join(bits)
    if d.get(p + "spouse"):
        txt += f", casado(a) com {d[p + 'spouse']}, que também outorga"
    return txt


def landlord(d, comp, co_name, co_email):
    return person_text(d, "a_"), d.get("a_name") or "", d.get("a_email") or "{a_email}"


def _agency(s=None):
    s = s or core.get_settings()
    c = s.get("company") or {}
    comp, name, email = company_block(s)
    ami = c.get("ami") or ""
    return comp + (f", titular da licença AMI n.º {ami}" if ami and "AMI" not in comp else ""), name, email, ami


def _mediation_txt(d, s=None):
    _, name, _, ami = _agency(s)
    who = "Promitente Vendedor" if (d.get("fee_by") or "seller") == "seller" else "Promitente Comprador"
    if d.get("kind") == "trespasse":
        who = "Trespassante" if (d.get("fee_by") or "seller") == "seller" else "Trespassário"
    return (f"O negócio foi promovido pela mediadora {name}" + (f", titular da licença AMI n.º {ami}" if ami else "") +
            f", cuja remuneração é paga pelo {who}, nos termos do respetivo contrato de mediação imobiliária.")


_base_lease_clauses = lease_clauses


def lease_clauses(kind, purpose):
    out = _base_lease_clauses(kind, purpose)
    i = next(n for n, c in enumerate(out) if c[0] == "renda") + 1
    out.insert(i, ("gestao", "Gestão do arrendamento", "O Senhorio confiou a gestão deste arrendamento à mediadora {co_name}, a quem o "
                   "Arrendatário paga a renda, na conta indicada na cláusula {c:renda}, e dirige os pedidos e as comunicações correntes. As "
                   "comunicações que a lei exige que sejam feitas ao Senhorio fazem-se também para a morada deste.", False))
    return out


_base_default_clauses = default_clauses


def default_clauses(kind, data):
    out = _base_default_clauses(kind, data)
    for c in out:
        if c["id"] == "gestao" and kind == "lease":
            c["on"] = bool((data or {}).get("managed"))
        if c["id"] == "mediacao":
            c["on"] = bool((data or {}).get("mediation"))
    return out


def cpcv_clauses(d):
    out = [c for c in _base_cpcv_clauses(dict(d, side="sell")) if c[0] != "mediacao"]
    i = next(n for n, c in enumerate(out) if c[0] == "despesas")
    out.insert(i, ("mediacao", "Mediação imobiliária", "{mediation_txt}", bool(d.get("mediation"))))
    out = [(cid, title, text.replace("empresa {co_email}; outra parte {o_email}", "Promitente Vendedor {a_email}; Promitente Comprador {b_email}"), on)
           for cid, title, text, on in out]
    return [(cid, t, x, (True if cid == "cessao" else on)) for cid, t, x, on in out]


def gestao_clauses(d):
    rep = "mensalmente" if (d.get("report") or "monthly") == "monthly" else "trimestralmente"
    return [
        ("objeto", "Objeto", "O Proprietário encarrega a Mediadora da gestão do arrendamento {imovel_g}{find_txt}.", True),
        ("servicos", "Serviços", "A gestão inclui: cobrar as rendas e controlar os pagamentos; emitir os avisos de renda em atraso; acompanhar o "
         "estado do imóvel e as reparações; tratar com o arrendatário os assuntos correntes; preparar a atualização anual da renda; "
         "e entregar ao Proprietário um relatório {rep_txt} com as rendas recebidas, as despesas pagas e os honorários.", True),
        ("honorarios", "Honorários", "Pela gestão o Proprietário paga à Mediadora {fee_txt}, acrescidos de IVA à taxa de {fee_vat} %, descontados "
         "das rendas recebidas e faturados mensalmente.", True),
        ("rendas", "Entrega das rendas", "A Mediadora transfere para o Proprietário, no prazo de {transfer_days} dias após o recebimento, as rendas "
         "recebidas, deduzidas dos honorários e das despesas autorizadas, para a conta com o IBAN {owner_iban}.", True),
        ("reparacoes", "Reparações e despesas", "A Mediadora pode mandar fazer, por conta do Proprietário, reparações urgentes ou de valor até "
         "{repair_limit} € cada, informando-o logo que possível. As reparações de valor superior e as obras dependem de autorização escrita do "
         "Proprietário, salvo as urgentes necessárias para evitar danos maiores.", True),
        ("poderes", "Poderes", "Para os atos desta gestão, a Mediadora representa o Proprietário perante o arrendatário. Não pode celebrar, alterar, "
         "renovar ou fazer cessar o contrato de arrendamento, nem receber ou devolver a caução, sem autorização escrita do Proprietário.", True),
        ("fiscal", "Obrigações fiscais", "O Proprietário continua responsável pelas suas obrigações fiscais como senhorio, nomeadamente a "
         "comunicação do contrato à Autoridade Tributária e Aduaneira, os recibos de renda eletrónicos e a declaração dos rendimentos. A Mediadora "
         "entrega-lhe os dados necessários.", True),
        ("prazo", "Prazo", "Este contrato tem início em {start} e dura {duration}, renovando-se por iguais períodos se nenhuma das partes o "
         "denunciar por escrito com a antecedência mínima de {notice_days} dias.", True),
        ("fim", "Cessação", "Findo o contrato, a Mediadora presta contas finais no prazo de 30 dias e entrega ao Proprietário os valores em seu "
         "poder, as chaves e os documentos do arrendamento.", True),
        ("seguro", "Seguro de responsabilidade civil", "A Mediadora declara ter seguro de responsabilidade civil, nos termos da Lei n.º 15/2013, "
         "de 8 de fevereiro.", True),
        ("comunicacoes", "Comunicações", "As comunicações fazem-se por escrito para as moradas e endereços de correio eletrónico indicados neste "
         "contrato: Proprietário {a_email}; Mediadora {co_email}.", True),
        ("dados", "Dados pessoais", "A Mediadora trata os dados pessoais do Proprietário e do arrendatário apenas para a execução deste contrato e o "
         "cumprimento das obrigações legais, nos termos do Regulamento Geral sobre a Proteção de Dados.", True),
        ("foro", "Lei e foro", "Este contrato rege-se pela lei portuguesa. Para os litígios dele emergentes é competente o tribunal da comarca de {court}.", True),
    ]


def trespasse_clauses(d):
    prom = (d.get("variant") or "promessa") == "promessa"
    A, B = "Trespassante", "Trespassário"
    verb = "promete trespassar" if prom else "trespassa"
    verb_b = ", que promete aceitar o trespasse" if prom else ", que aceita"
    rented = bool(str(d.get("landlord") or "").strip())
    return [
        ("objeto", "Objeto", f"O {A} é dono do estabelecimento comercial {{shop_txt}}, e {verb} ao {B}{verb_b}, o estabelecimento com todos os "
         "elementos que o compõem: a posição de arrendatário quando exista, o mobiliário, o equipamento, as instalações, a clientela, o nome e "
         "as licenças, conforme o inventário anexo, assinado pelas partes.", True),
        ("preco", "Preço", "O preço do trespasse é de {price} € ({price_words}){pay_txt_t}", True),
        ("sinal", "Sinal", f"A quantia de {{deposit}} € é paga nesta data a título de sinal e princípio de pagamento, por {{deposit_means_txt}}"
         f"{{deposit_ref_txt}}, e o {A} dá dela quitação com a assinatura deste contrato.", prom),
        ("definitivo", "Contrato definitivo", "O contrato de trespasse é celebrado por escrito até {deed_by}, em data e local marcados pelo "
         f"{B}, que avisa o {A} com a antecedência mínima de 10 dias.", prom),
        ("passivo", "Dívidas e encargos", f"O estabelecimento é transmitido livre de dívidas. As dívidas a fornecedores, ao Estado, à Segurança "
         f"Social, ao senhorio e a terceiros com origem até à entrega são da exclusiva responsabilidade do {A}, que indemniza o {B} se este for "
         "chamado a pagá-las.", True),
        ("senhorio", "Senhorio", f"O imóvel onde funciona o estabelecimento está arrendado a {{landlord}}, pelo contrato celebrado em {{lease_date}}, "
         f"com a renda atual de {{rent}} €. O {A} comunica o trespasse ao senhorio no prazo de um mês, nos termos do n.º 3 do artigo 1112.º do "
         "Código Civil. " + ("Este contrato fica sem efeito, com devolução do sinal em singelo, se o senhorio exercer o direito de preferência "
                             "previsto no n.º 4 do mesmo artigo." if prom else ""), rented),
        ("trabalhadores", "Trabalhadores", "Os contratos de trabalho dos trabalhadores do estabelecimento ({staff}) transmitem-se ao Trespassário, "
         f"nos termos do artigo 285.º do Código do Trabalho. O {A} paga os créditos dos trabalhadores vencidos até à entrega e informa-os da "
         "transmissão nos termos da lei.", bool(core._int(d.get("staff")))),
        ("entrega", "Entrega", f"O estabelecimento é entregue ao {B} em {{handover}}, em funcionamento, com as chaves, os documentos e as "
         "licenças, e no estado em que se encontra, que o Trespassário declara conhecer.", True),
        ("concorrencia", "Não concorrência", f"Durante {{noncompete_years}} anos a contar da entrega, o {A} não pode exercer, direta ou "
         "indiretamente, atividade igual ou concorrente num raio de {noncompete_km} km do estabelecimento.", True),
        ("incumprimento", "Incumprimento", f"Se o {B} não cumprir, o {A} pode fazer suas as quantias recebidas; se o incumprimento for do {A}, o "
         f"{B} pode exigir a devolução em dobro do que entregou, nos termos do artigo 442.º do Código Civil.", prom),
        ("mediacao", "Mediação", "{mediation_txt}", bool(d.get("mediation"))),
        ("comunicacoes", "Comunicações", f"As comunicações fazem-se por escrito para as moradas e endereços de correio eletrónico indicados neste "
         f"contrato: {A} {{a_email}}; {B} {{b_email}}.", True),
        ("dados", "Dados pessoais", "As partes tratam os dados pessoais trocados apenas para a execução deste contrato e o cumprimento das obrigações "
         "legais, nos termos do Regulamento Geral sobre a Proteção de Dados.", True),
        ("foro", "Lei e foro", "Este contrato rege-se pela lei portuguesa. Para os litígios dele emergentes é competente o tribunal da comarca de {court}.", True),
    ]


CLAUSE_FNS = {"cpcv": cpcv_clauses, "end": end_clauses, "gestao": gestao_clauses, "trespasse": trespasse_clauses}
COMPOSED |= {"mediation_txt", "imovel_g", "find_txt", "rep_txt", "fee_txt", "shop_txt", "pay_txt_t"}
_base_context_extra = context_extra


def context_extra(kind, d, ctx):
    s = core.get_settings()
    ctx["mediation_txt"] = _mediation_txt(d, s)
    ctx["co_name"] = _agency(s)[1]
    if kind in ("cpcv", "end"):
        _base_context_extra(kind, d, ctx)
    if kind == "gestao":
        where = ", ".join(x for x in (d.get("unit_name"), d.get("address") or "{address}", f"concelho de {d['municipality']}" if d.get("municipality") else "") if x)
        ctx["imovel_g"] = f"do imóvel sito em {where}" + (f", inscrito na matriz predial urbana sob o artigo {d['artigo']}" if d.get("artigo") else "")
        ctx["find_txt"] = (", incluindo a procura, a apresentação e a verificação da solvência de candidatos a arrendatário, cabendo sempre ao "
                           "Proprietário a escolha final" if d.get("find_tenant") else "")
        ctx["rep_txt"] = "mensal" if (d.get("report") or "monthly") == "monthly" else "trimestral"
        months = core._int(d.get("months")) or 0
        if months:
            ctx["duration"] = _months_txt(months)
        v = _num(d.get("fee_value"))
        if v is None:
            ctx["fee_txt"] = "{fee_value}"
        elif (d.get("fee_kind") or "pct") == "pct":
            ctx["fee_txt"] = f"{str(v).rstrip('0').rstrip('.').replace('.', ',')} % de cada renda recebida"
        else:
            ctx["fee_txt"] = f"{ct.money_pt(v)} € ({ct.euros_words(v)}) por mês"
    if kind == "trespasse":
        ctx.update(price=_money(d.get("price")), price_words=_words(d.get("price")), deposit=_money(d.get("deposit")), rent=_money(d.get("rent")))
        bits = [f"denominado {d['shop_name']}" if d.get("shop_name") else "", f"dedicado a {d['activity']}" if d.get("activity") else "",
                "sito em " + (d.get("address") or "{address}") + (f", concelho de {d['municipality']}" if d.get("municipality") else "")]
        if d.get("lic_number"):
            bits.append(f"com a licença ou registo n.º {d['lic_number']}")
        ctx["shop_txt"] = ", ".join(x for x in bits if x)
        prom = (d.get("variant") or "promessa") == "promessa"
        price, dep = _num(d.get("price")), _num(d.get("deposit")) or 0
        if prom and price is not None:
            ctx["pay_txt_t"] = f", pago {ct.money_pt(dep)} € nesta data como sinal e {ct.money_pt(price - dep)} € na assinatura do contrato definitivo."
        elif prom:
            ctx["pay_txt_t"] = ", pago o sinal nesta data e o remanescente na assinatura do contrato definitivo."
        else:
            ctx["pay_txt_t"] = ", pago integralmente nesta data por " + ("transferência bancária" if (d.get("deposit_means") or "transfer") == "transfer" else "cheque bancário") + \
                               (f" ({d['deposit_ref']})" if d.get("deposit_ref") else "") + ", de que o Trespassante dá quitação."
        ctx["deposit_means_txt"] = "transferência bancária" if (d.get("deposit_means") or "transfer") == "transfer" else "cheque bancário"
        ctx["deposit_ref_txt"] = f" ({d['deposit_ref']})" if d.get("deposit_ref") else ""
    return ctx


def render_extra(kind, d, comp, co_name):
    agency, aname, _, _ = _agency()
    if kind == "cpcv":
        parties = [("PRIMEIRO OUTORGANTE (Promitente Vendedor)", person_text(d, "a_")), ("SEGUNDO OUTORGANTE (Promitente Comprador)", person_text(d, "b_"))]
        signers = [("O Promitente Vendedor", d.get("a_name") or ""), ("O Promitente Comprador", d.get("b_name") or "")]
        for p in ("a_", "b_"):
            if d.get(p + "spouse"):
                signers.append(("O Cônjuge", d[p + "spouse"]))
        return ("CONTRATO-PROMESSA DE COMPRA E VENDA", parties,
                "É celebrado o presente contrato-promessa de compra e venda, que se rege pelas cláusulas seguintes e pelos artigos 410.º e seguintes do Código Civil.",
                signers)
    if kind == "gestao":
        return ("CONTRATO DE GESTÃO DE ARRENDAMENTO", [("PRIMEIRO OUTORGANTE (Proprietário)", person_text(d, "a_")), ("SEGUNDO OUTORGANTE (Mediadora)", agency)],
                "É celebrado o presente contrato de prestação de serviços de gestão de arrendamento, que se rege pelas cláusulas seguintes e pelos artigos "
                "1154.º e seguintes do Código Civil.", [("O Proprietário", d.get("a_name") or ""), ("A Mediadora", aname)])
    if kind == "trespasse":
        prom = (d.get("variant") or "promessa") == "promessa"
        parties = [("PRIMEIRO OUTORGANTE (Trespassante)", person_text(d, "a_")), ("SEGUNDO OUTORGANTE (Trespassário)", person_text(d, "b_"))]
        signers = [("O Trespassante", d.get("a_name") or ""), ("O Trespassário", d.get("b_name") or "")] + \
                  ([("O Cônjuge", d["a_spouse"])] if d.get("a_spouse") else [])
        return ("CONTRATO-PROMESSA DE TRESPASSE" if prom else "CONTRATO DE TRESPASSE", parties,
                ("É celebrado o presente contrato-promessa de trespasse, que se rege pelas cláusulas seguintes, pelos artigos 410.º e seguintes e pelo "
                 "artigo 1112.º do Código Civil." if prom else
                 "É celebrado o presente contrato de trespasse de estabelecimento comercial, que se rege pelas cláusulas seguintes e pelo artigo 1112.º do Código Civil."),
                signers)
    return _base_render_extra(kind, d, comp, co_name)


def warnings_extra(kind, d):
    w = []
    if kind == "cpcv":
        price, dep = _num(d.get("price")) or 0, _num(d.get("deposit")) or 0
        if not d.get("lic_number"):
            w.append("w_cpcv_licence")
        w.append("w_cpcv_410")
        if price and dep + (_num(d.get("boost")) or 0) > price:
            w.append("w_cpcv_over")
        if d.get("a_marital") and "casad" in core.plain(d.get("a_marital")) and not d.get("a_spouse"):
            w.append("w_cpcv_spouse")
    elif kind == "end":
        w += _base_warnings_extra(kind, d)
    elif kind == "gestao":
        if not str(d.get("owner_iban") or "").strip():
            w.append("w_ges_iban")
    elif kind == "trespasse":
        if str(d.get("landlord") or "").strip():
            w.append("w_tr_landlord")
        w.append("w_tr_inventory")
    return w


def prefill(kind, pid=None, rid=None, person_id=None):
    """Property Archive: the people come from the process (owner, buyer, tenant) or the managed rental (owner, tenant)."""
    s = core.get_settings()
    d = defaults(kind)
    co = s.get("company") or {}
    people = {}
    con = core.db(s)
    try:
        if rid:
            r = con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone()
            r = dict(r) if r else None
            if r:
                d["rental_id"] = rid
                pid = pid or r.get("property_id")
                people["a_"] = r.get("owner_id")
                people["t_"] = r.get("tenant_id")
                for k in ("address", "rent", "deposit", "due_day", "start"):
                    if r.get(k) and k != "start" or (k == "start" and kind in ("lease",)):
                        if r.get(k):
                            d[k] = r[k]
                if kind == "lease":
                    d["managed"] = bool(r.get("rent_to_me"))
                    if r.get("start") and r.get("end_date"):
                        try:
                            a, b = date.fromisoformat(r["start"]), date.fromisoformat(r["end_date"])
                            d["months"] = max(1, (b.year - a.year) * 12 + b.month - a.month + (1 if b.day >= a.day - 1 else 0))
                        except ValueError:
                            pass
                if kind == "end":
                    d["lease_date"] = r.get("start") or ""
                    if r.get("deposit"):
                        d["deposit_back"] = r["deposit"]
                if kind == "gestao":
                    d["start"] = r.get("start") or d.get("start")
                    if r.get("fee_kind") in ("pct", "fixed"):
                        d["fee_kind"] = r["fee_kind"]
                    if r.get("fee_value"):
                        d["fee_value"] = r["fee_value"]
                    if r.get("fee_vat"):
                        d["fee_vat"] = core._int(r["fee_vat"]) or d["fee_vat"]
        if pid:
            p = core.get_property(con, pid)
            if p:
                d["property_id"] = pid
                for k in ("address", "artigo", "descricao"):
                    if p.get(k) and not d.get(k):
                        d[k] = p[k]
                d["municipality"] = d.get("municipality") or p.get("place") or ""
                d["court"] = p.get("place") or ""
                d["place"] = p.get("place") or ""
                if p.get("price") and kind in ("cpcv", "trespasse"):
                    v = core._num(p["price"])
                    if v:
                        d["price"] = "%.2f" % v
                if p.get("price") and kind == "lease" and not d.get("rent"):
                    d["rent"] = p["price"]
                for x in core.process_people(con, pid):
                    if x["role"] == "owner":
                        people.setdefault("a_", x["id"])
                    elif x["role"] == "buyer":
                        people.setdefault("b_", x["id"])
                    elif x["role"] == "tenant":
                        people.setdefault("t_", x["id"])
        if person_id:
            people.setdefault({"lease": "t_", "end": "t_"}.get(kind, "b_"), person_id)
        for pre, pidx in people.items():
            if not pidx:
                continue
            if pre == "b_" and kind not in ("cpcv", "trespasse"):
                continue
            if pre == "t_" and kind not in ("lease", "end"):
                continue
            x = con.execute("SELECT * FROM people WHERE id=?", (pidx,)).fetchone()
            if x:
                d.update(person_fields(dict(x), pre))
    finally:
        con.close()
    d["court"] = d.get("court") or (co.get("city") or "")
    d["place"] = d.get("place") or (co.get("city") or "")
    d["clauses"] = default_clauses(kind, d)
    return d


def person_fields(x, prefix):
    out = {prefix + "person": x["id"]}
    for k in ("name", "tax", "address", "email", "nationality", "id_number", "id_valid"):
        out[prefix + k] = x.get(k) or ""
    out[prefix + "marital"] = ", ".join(v for v in (x.get("marital"), x.get("regime")) if v)
    out[prefix + "id_type"] = ""
    if x.get("spouse") and prefix in ("a_", "b_"):
        out[prefix + "spouse"] = x["spouse"]
    return out
