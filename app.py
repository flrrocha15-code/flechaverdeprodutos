import os
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass
from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, session, send_file
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from werkzeug.middleware.proxy_fix import ProxyFix
from datetime import datetime
from database import get_db, init_db, SQL_UPSERT_PRECO, SQL_INSERT_FORNECEDOR
from auth import login_required, check_credentials

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'flecha-verde-dev-key-troque-em-producao')
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)


@app.context_processor
def inject_globals():
    return {'now': datetime.now()}


# ─────────────────────────────────────────────
# AUTH
# ─────────────────────────────────────────────

@app.route('/login', methods=['GET', 'POST'])
def login():
    if session.get('logged_in'):
        return redirect(url_for('index'))
    if request.method == 'POST':
        user = request.form.get('username', '').strip()
        pwd  = request.form.get('password', '')
        if check_credentials(user, pwd):
            session['logged_in'] = True
            session['username'] = user
            dest = request.args.get('next') or url_for('index')
            return redirect(dest)
        flash('Usuário ou senha incorretos.', 'danger')
    return render_template('login.html')


@app.route('/logout')
def logout():
    session.clear()
    flash('Sessão encerrada.', 'info')
    return redirect(url_for('login'))


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────

def produto_com_preco(produto_id):
    conn = get_db()
    produto = conn.execute("SELECT * FROM produtos WHERE id = ?", (produto_id,)).fetchone()
    if not produto:
        conn.close()
        return None

    precos = conn.execute("""
        SELECT p.preco_unitario, f.nome as fornecedor_nome, f.id as fornecedor_id
        FROM precos p
        JOIN fornecedores f ON f.id = p.fornecedor_id
        WHERE p.produto_id = ?
        ORDER BY p.preco_unitario ASC
    """, (produto_id,)).fetchall()
    conn.close()

    produto = dict(produto)
    produto['precos'] = [dict(p) for p in precos]
    produto['melhor_preco'] = precos[0]['preco_unitario'] if precos else None
    produto['melhor_fornecedor'] = precos[0]['fornecedor_nome'] if precos else None
    produto['melhor_fornecedor_id'] = precos[0]['fornecedor_id'] if precos else None
    if produto['melhor_preco'] is not None:
        produto['preco_venda'] = round(produto['melhor_preco'] * (1 + produto['markup']), 2)
    else:
        produto['preco_venda'] = None
    return produto


def produtos_com_preco(filtros=None):
    conn = get_db()
    query = "SELECT id FROM produtos WHERE ativo = 1"
    params = []
    if filtros:
        if filtros.get('categoria'):
            query += " AND categoria = ?"
            params.append(filtros['categoria'])
        if filtros.get('subcategoria'):
            query += " AND subcategoria = ?"
            params.append(filtros['subcategoria'])
        if filtros.get('busca'):
            query += " AND (nome LIKE ? OR tipo_modelo LIKE ?)"
            params.extend([f"%{filtros['busca']}%", f"%{filtros['busca']}%"])
    query += " ORDER BY categoria, subcategoria, nome"
    ids = conn.execute(query, params).fetchall()
    conn.close()
    return [produto_com_preco(r['id']) for r in ids]


# ─────────────────────────────────────────────
# CATÁLOGO
# ─────────────────────────────────────────────

@app.route('/')
@login_required
def index():
    conn = get_db()
    categorias = conn.execute(
        "SELECT DISTINCT categoria FROM produtos WHERE ativo=1 ORDER BY categoria"
    ).fetchall()
    conn.close()

    busca       = request.args.get('busca', '').strip()
    categoria   = request.args.get('categoria', '').strip()
    subcategoria = request.args.get('subcategoria', '').strip()

    filtros = {}
    if busca:        filtros['busca'] = busca
    if categoria:    filtros['categoria'] = categoria
    if subcategoria: filtros['subcategoria'] = subcategoria

    produtos = produtos_com_preco(filtros)

    conn = get_db()
    q = "SELECT DISTINCT subcategoria FROM produtos WHERE ativo=1 AND subcategoria IS NOT NULL"
    if categoria:
        subcategorias = conn.execute(q + " AND categoria = ?", [categoria]).fetchall()
    else:
        subcategorias = conn.execute(q).fetchall()
    conn.close()

    return render_template('index.html',
                           produtos=produtos, categorias=categorias,
                           subcategorias=subcategorias, busca=busca,
                           categoria_sel=categoria, subcategoria_sel=subcategoria)


# ─────────────────────────────────────────────
# ADMIN – PRODUTOS
# ─────────────────────────────────────────────

@app.route('/admin')
@login_required
def admin():
    conn = get_db()
    categorias = conn.execute(
        "SELECT DISTINCT categoria FROM produtos ORDER BY categoria"
    ).fetchall()
    conn.close()
    return render_template('admin/index.html',
                           produtos=produtos_com_preco(), categorias=categorias)


@app.route('/admin/produto/novo', methods=['GET', 'POST'])
@login_required
def admin_novo_produto():
    conn = get_db()
    fornecedores = conn.execute("SELECT * FROM fornecedores ORDER BY nome").fetchall()
    categorias   = conn.execute("SELECT DISTINCT categoria FROM produtos ORDER BY categoria").fetchall()
    conn.close()

    if request.method == 'POST':
        categoria   = request.form.get('categoria') or request.form.get('categoria_nova', '').strip()
        subcategoria = request.form.get('subcategoria', '').strip() or None
        nome        = request.form.get('nome', '').strip()
        tipo_modelo = request.form.get('tipo_modelo', '').strip() or None
        descricao   = request.form.get('descricao', '').strip() or None
        quantidade  = int(request.form.get('quantidade', 0) or 0)
        markup      = float(request.form.get('markup', 1.0) or 1.0)

        if not categoria or not nome:
            flash('Categoria e Nome são obrigatórios.', 'danger')
            return render_template('admin/produto_form.html',
                                   fornecedores=fornecedores, categorias=categorias, produto=None)

        conn = get_db()
        produto_id = conn.insert(
            "INSERT INTO produtos (categoria,subcategoria,nome,tipo_modelo,descricao,quantidade,markup) "
            "VALUES (?,?,?,?,?,?,?)",
            (categoria, subcategoria, nome, tipo_modelo, descricao, quantidade, markup)
        )
        for fid, preco in zip(request.form.getlist('fornecedor_id[]'), request.form.getlist('preco[]')):
            if fid and preco:
                try:
                    pf = float(preco.replace(',', '.'))
                    if pf > 0:
                        conn.execute(SQL_UPSERT_PRECO, (produto_id, int(fid), pf))
                except ValueError:
                    pass
        conn.commit()
        conn.close()
        flash(f'Produto "{nome}" cadastrado!', 'success')
        return redirect(url_for('admin_editar_produto', produto_id=produto_id))

    return render_template('admin/produto_form.html',
                           fornecedores=fornecedores, categorias=categorias, produto=None)


@app.route('/admin/produto/<int:produto_id>/editar', methods=['GET', 'POST'])
@login_required
def admin_editar_produto(produto_id):
    conn = get_db()
    fornecedores = conn.execute("SELECT * FROM fornecedores ORDER BY nome").fetchall()
    categorias   = conn.execute("SELECT DISTINCT categoria FROM produtos ORDER BY categoria").fetchall()
    conn.close()

    produto = produto_com_preco(produto_id)
    if not produto:
        flash('Produto não encontrado.', 'danger')
        return redirect(url_for('admin'))

    if request.method == 'POST':
        categoria   = request.form.get('categoria') or request.form.get('categoria_nova', '').strip()
        subcategoria = request.form.get('subcategoria', '').strip() or None
        nome        = request.form.get('nome', '').strip()
        tipo_modelo = request.form.get('tipo_modelo', '').strip() or None
        descricao   = request.form.get('descricao', '').strip() or None
        quantidade  = int(request.form.get('quantidade', 0) or 0)
        markup      = float(request.form.get('markup', 1.0) or 1.0)

        if not categoria or not nome:
            flash('Categoria e Nome são obrigatórios.', 'danger')
        else:
            conn = get_db()
            conn.execute(
                "UPDATE produtos SET categoria=?,subcategoria=?,nome=?,tipo_modelo=?,"
                "descricao=?,quantidade=?,markup=? WHERE id=?",
                (categoria, subcategoria, nome, tipo_modelo, descricao, quantidade, markup, produto_id)
            )
            conn.execute("DELETE FROM precos WHERE produto_id = ?", (produto_id,))
            for fid, preco in zip(request.form.getlist('fornecedor_id[]'), request.form.getlist('preco[]')):
                if fid and preco:
                    try:
                        pf = float(preco.replace(',', '.'))
                        if pf > 0:
                            conn.execute(SQL_UPSERT_PRECO, (produto_id, int(fid), pf))
                    except ValueError:
                        pass
            conn.commit()
            conn.close()
            flash(f'Produto "{nome}" atualizado!', 'success')
            produto = produto_com_preco(produto_id)

    return render_template('admin/produto_form.html',
                           fornecedores=fornecedores, categorias=categorias, produto=produto)


@app.route('/admin/produto/<int:produto_id>/markup', methods=['POST'])
@login_required
def admin_atualizar_markup(produto_id):
    try:
        markup = float(request.form.get('markup', '').replace(',', '.'))
        conn = get_db()
        conn.execute("UPDATE produtos SET markup=? WHERE id=?", (markup, produto_id))
        conn.commit()
        conn.close()
        return jsonify({'ok': True, 'markup': markup})
    except Exception as e:
        return jsonify({'ok': False, 'erro': str(e)}), 400


@app.route('/admin/produto/<int:produto_id>/excluir', methods=['POST'])
@login_required
def admin_excluir_produto(produto_id):
    conn = get_db()
    p = conn.execute("SELECT nome FROM produtos WHERE id=?", (produto_id,)).fetchone()
    if p:
        conn.execute("UPDATE produtos SET ativo=0 WHERE id=?", (produto_id,))
        conn.commit()
        flash(f'Produto "{p["nome"]}" removido.', 'success')
    conn.close()
    return redirect(url_for('admin'))


# ─────────────────────────────────────────────
# ADMIN – FORNECEDORES
# ─────────────────────────────────────────────

@app.route('/admin/fornecedores')
@login_required
def admin_fornecedores():
    conn = get_db()
    fornecedores = conn.execute("""
        SELECT f.*, COUNT(p.id) as total_produtos
        FROM fornecedores f
        LEFT JOIN precos p ON p.fornecedor_id = f.id
        GROUP BY f.id ORDER BY f.nome
    """).fetchall()
    conn.close()
    return render_template('admin/fornecedores.html', fornecedores=fornecedores)


@app.route('/admin/fornecedor/novo', methods=['POST'])
@login_required
def admin_novo_fornecedor():
    nome = request.form.get('nome', '').strip()
    if not nome:
        flash('Nome obrigatório.', 'danger')
        return redirect(url_for('admin_fornecedores'))
    conn = get_db()
    try:
        conn.execute(SQL_INSERT_FORNECEDOR, (nome,))
        conn.commit()
        flash(f'Fornecedor "{nome}" cadastrado!', 'success')
    except Exception:
        flash(f'Fornecedor "{nome}" já existe.', 'warning')
    conn.close()
    return redirect(url_for('admin_fornecedores'))


@app.route('/admin/fornecedor/<int:forn_id>/editar', methods=['POST'])
@login_required
def admin_editar_fornecedor(forn_id):
    nome = request.form.get('nome', '').strip()
    if not nome:
        flash('Nome obrigatório.', 'danger')
        return redirect(url_for('admin_fornecedores'))
    conn = get_db()
    try:
        conn.execute("UPDATE fornecedores SET nome=? WHERE id=?", (nome, forn_id))
        conn.commit()
        flash(f'Fornecedor atualizado para "{nome}".', 'success')
    except Exception:
        flash('Já existe um fornecedor com esse nome.', 'warning')
    conn.close()
    return redirect(url_for('admin_fornecedores'))


@app.route('/admin/fornecedor/<int:forn_id>/excluir', methods=['POST'])
@login_required
def admin_excluir_fornecedor(forn_id):
    conn = get_db()
    f = conn.execute("SELECT nome FROM fornecedores WHERE id=?", (forn_id,)).fetchone()
    if f:
        conn.execute("DELETE FROM precos WHERE fornecedor_id=?", (forn_id,))
        conn.execute("DELETE FROM fornecedores WHERE id=?", (forn_id,))
        conn.commit()
        flash(f'Fornecedor "{f["nome"]}" excluído.', 'success')
    conn.close()
    return redirect(url_for('admin_fornecedores'))


# ─────────────────────────────────────────────
# PEDIDOS
# ─────────────────────────────────────────────

@app.route('/pedidos')
@login_required
def pedidos():
    conn = get_db()
    pedidos = conn.execute("""
        SELECT pd.*, f.nome as fornecedor_nome,
               COUNT(pi.id) as total_itens,
               SUM(pi.quantidade * pi.preco_unitario) as total_valor
        FROM pedidos pd
        JOIN fornecedores f ON f.id = pd.fornecedor_id
        LEFT JOIN pedido_itens pi ON pi.pedido_id = pd.id
        GROUP BY pd.id, f.nome, pd.fornecedor_id, pd.data_criacao, pd.status,
                 pd.observacoes, pd.estoque_baixado
        ORDER BY pd.data_criacao DESC, pd.id DESC
    """).fetchall()
    fornecedores = conn.execute("SELECT * FROM fornecedores ORDER BY nome").fetchall()
    conn.close()
    return render_template('pedidos/index.html', pedidos=pedidos, fornecedores=fornecedores)


@app.route('/pedidos/novo', methods=['GET', 'POST'])
@login_required
def pedido_novo():
    conn = get_db()
    fornecedores = conn.execute("SELECT * FROM fornecedores ORDER BY nome").fetchall()
    conn.close()

    if request.method == 'POST':
        forn_id = request.form.get('fornecedor_id')
        obs = request.form.get('observacoes', '').strip() or None
        if not forn_id:
            flash('Selecione um fornecedor.', 'danger')
            return render_template('pedidos/novo.html', fornecedores=fornecedores)

        conn = get_db()
        pedido_id = conn.insert(
            "INSERT INTO pedidos (fornecedor_id, observacoes) VALUES (?,?)",
            (int(forn_id), obs)
        )
        conn.commit()
        conn.close()
        return redirect(url_for('pedido_editar', pedido_id=pedido_id))

    return render_template('pedidos/novo.html', fornecedores=fornecedores)


@app.route('/pedidos/<int:pedido_id>', methods=['GET', 'POST'])
@login_required
def pedido_editar(pedido_id):
    conn = get_db()
    pedido = conn.execute("""
        SELECT pd.*, f.nome as fornecedor_nome
        FROM pedidos pd JOIN fornecedores f ON f.id = pd.fornecedor_id
        WHERE pd.id = ?
    """, (pedido_id,)).fetchone()
    if not pedido:
        flash('Pedido não encontrado.', 'danger')
        conn.close()
        return redirect(url_for('pedidos'))

    if request.method == 'POST':
        action = request.form.get('action')

        if action == 'add_item':
            produto_id = request.form.get('produto_id')
            quantidade = int(request.form.get('quantidade', 1) or 1)
            preco = request.form.get('preco_unitario', '').replace(',', '.')
            if produto_id and preco:
                try:
                    pf = float(preco)
                    if pf > 0:
                        exists = conn.execute(
                            "SELECT id FROM pedido_itens WHERE pedido_id=? AND produto_id=?",
                            (pedido_id, int(produto_id))
                        ).fetchone()
                        if exists:
                            conn.execute(
                                "UPDATE pedido_itens SET quantidade=quantidade+?,preco_unitario=? WHERE id=?",
                                (quantidade, pf, exists['id'])
                            )
                        else:
                            conn.execute(
                                "INSERT INTO pedido_itens (pedido_id,produto_id,quantidade,preco_unitario) VALUES (?,?,?,?)",
                                (pedido_id, int(produto_id), quantidade, pf)
                            )
                        conn.commit()
                        flash('Item adicionado.', 'success')
                except ValueError:
                    flash('Preço inválido.', 'danger')

        elif action == 'remove_item':
            item_id = request.form.get('item_id')
            if item_id:
                conn.execute("DELETE FROM pedido_itens WHERE id=? AND pedido_id=?",
                             (int(item_id), pedido_id))
                conn.commit()

        elif action == 'update_item':
            item_id = request.form.get('item_id')
            qtd  = request.form.get('quantidade', 1)
            preco = request.form.get('preco_unitario', '').replace(',', '.')
            if item_id:
                try:
                    conn.execute(
                        "UPDATE pedido_itens SET quantidade=?,preco_unitario=? WHERE id=? AND pedido_id=?",
                        (int(qtd), float(preco), int(item_id), pedido_id)
                    )
                    conn.commit()
                except Exception:
                    pass

        elif action == 'update_status':
            status = request.form.get('status')
            obs    = request.form.get('observacoes', '').strip() or None
            if status in ('rascunho', 'enviado', 'recebido'):
                conn.execute("UPDATE pedidos SET status=?,observacoes=? WHERE id=?",
                             (status, obs, pedido_id))
                conn.commit()
                flash('Pedido atualizado.', 'success')
                if status == 'recebido':
                    p = conn.execute("SELECT estoque_baixado FROM pedidos WHERE id=?",
                                     (pedido_id,)).fetchone()
                    if p and not p['estoque_baixado']:
                        flash('Clique em "Dar Entrada no Estoque" para atualizar o estoque.', 'info')

        elif action == 'excluir':
            conn.execute("DELETE FROM pedidos WHERE id=?", (pedido_id,))
            conn.commit()
            conn.close()
            flash('Pedido excluído.', 'success')
            return redirect(url_for('pedidos'))

        conn.close()
        return redirect(url_for('pedido_editar', pedido_id=pedido_id))

    # GET
    pedido = conn.execute("""
        SELECT pd.*, f.nome as fornecedor_nome
        FROM pedidos pd JOIN fornecedores f ON f.id = pd.fornecedor_id
        WHERE pd.id = ?
    """, (pedido_id,)).fetchone()

    itens = conn.execute("""
        SELECT pi.*, p.nome as produto_nome, p.categoria, p.subcategoria, p.tipo_modelo
        FROM pedido_itens pi
        JOIN produtos p ON p.id = pi.produto_id
        WHERE pi.pedido_id = ?
        ORDER BY p.categoria, p.nome
    """, (pedido_id,)).fetchall()

    produtos_forn = conn.execute("""
        SELECT p.id, p.nome, p.categoria, p.subcategoria, p.tipo_modelo,
               pr.preco_unitario, p.quantidade as qtd_estoque
        FROM produtos p
        JOIN precos pr ON pr.produto_id = p.id
        WHERE pr.fornecedor_id = ? AND p.ativo = 1
        ORDER BY p.categoria, p.nome
    """, (pedido['fornecedor_id'],)).fetchall()

    todos_produtos = conn.execute("""
        SELECT p.id, p.nome, p.categoria, p.subcategoria, p.tipo_modelo,
               MIN(pr.preco_unitario) as melhor_preco
        FROM produtos p
        LEFT JOIN precos pr ON pr.produto_id = p.id
        WHERE p.ativo = 1
        GROUP BY p.id, p.nome, p.categoria, p.subcategoria, p.tipo_modelo
        ORDER BY p.categoria, p.nome
    """).fetchall()

    total = sum(i['quantidade'] * i['preco_unitario'] for i in itens)
    conn.close()

    return render_template('pedidos/editar.html',
                           pedido=dict(pedido),
                           itens=[dict(i) for i in itens],
                           produtos_forn=[dict(p) for p in produtos_forn],
                           todos_produtos=[dict(p) for p in todos_produtos],
                           total=total)


@app.route('/pedidos/<int:pedido_id>/imprimir')
@login_required
def pedido_imprimir(pedido_id):
    conn = get_db()
    pedido = conn.execute("""
        SELECT pd.*, f.nome as fornecedor_nome
        FROM pedidos pd JOIN fornecedores f ON f.id = pd.fornecedor_id
        WHERE pd.id = ?
    """, (pedido_id,)).fetchone()
    if not pedido:
        flash('Pedido não encontrado.', 'danger')
        conn.close()
        return redirect(url_for('pedidos'))
    itens = conn.execute("""
        SELECT pi.*, p.nome as produto_nome, p.categoria, p.subcategoria, p.tipo_modelo
        FROM pedido_itens pi
        JOIN produtos p ON p.id = pi.produto_id
        WHERE pi.pedido_id = ?
        ORDER BY p.categoria, p.nome
    """, (pedido_id,)).fetchall()
    total = sum(i['quantidade'] * i['preco_unitario'] for i in itens)
    conn.close()
    return render_template('pedidos/imprimir.html',
                           pedido=dict(pedido),
                           itens=[dict(i) for i in itens],
                           total=total)


# ─────────────────────────────────────────────
# PEDIDO → ENTRADA NO ESTOQUE
# ─────────────────────────────────────────────

@app.route('/pedidos/<int:pedido_id>/dar_entrada', methods=['POST'])
@login_required
def pedido_dar_entrada(pedido_id):
    conn = get_db()
    pedido = conn.execute("SELECT * FROM pedidos WHERE id=?", (pedido_id,)).fetchone()
    if not pedido:
        flash('Pedido não encontrado.', 'danger')
        conn.close()
        return redirect(url_for('pedidos'))
    if pedido['estoque_baixado']:
        flash('Entrada já registrada anteriormente.', 'warning')
        conn.close()
        return redirect(url_for('pedido_editar', pedido_id=pedido_id))

    itens = conn.execute(
        "SELECT * FROM pedido_itens WHERE pedido_id=?", (pedido_id,)
    ).fetchall()

    data = request.form.get('data_entrada') or datetime.now().strftime('%Y-%m-%d')
    obs  = f"Entrada via Pedido #{pedido_id}"

    for item in itens:
        conn.execute(
            "INSERT INTO movimentacoes_estoque (produto_id,tipo,quantidade,pedido_id,data,observacoes) "
            "VALUES (?,?,?,?,?,?)",
            (item['produto_id'], 'entrada', item['quantidade'], pedido_id, data, obs)
        )
        conn.execute(
            "UPDATE produtos SET estoque_atual = estoque_atual + ? WHERE id=?",
            (item['quantidade'], item['produto_id'])
        )

    conn.execute("UPDATE pedidos SET estoque_baixado=1 WHERE id=?", (pedido_id,))
    conn.commit()
    conn.close()
    flash(f'{len(itens)} produto(s) lançados no estoque!', 'success')
    return redirect(url_for('pedido_editar', pedido_id=pedido_id))


# ─────────────────────────────────────────────
# ESTOQUE
# ─────────────────────────────────────────────

@app.route('/estoque')
@login_required
def estoque():
    conn = get_db()
    categoria = request.args.get('categoria', '').strip()
    busca     = request.args.get('busca', '').strip()
    alerta    = request.args.get('alerta', '').strip()

    query  = "SELECT p.*, MIN(pr.preco_unitario) as melhor_preco FROM produtos p LEFT JOIN precos pr ON pr.produto_id = p.id WHERE p.ativo = 1"
    params = []
    if categoria:
        query += " AND p.categoria = ?"
        params.append(categoria)
    if busca:
        query += " AND (p.nome LIKE ? OR p.tipo_modelo LIKE ?)"
        params.extend([f'%{busca}%', f'%{busca}%'])
    if alerta == '1':
        query += " AND p.estoque_atual <= p.estoque_minimo AND p.estoque_minimo > 0"
    query += " GROUP BY p.id ORDER BY p.categoria, p.nome"

    produtos   = conn.execute(query, params).fetchall()
    categorias = conn.execute(
        "SELECT DISTINCT categoria FROM produtos WHERE ativo=1 ORDER BY categoria"
    ).fetchall()
    resumo = conn.execute("""
        SELECT COUNT(*) as total_produtos,
               SUM(estoque_atual) as total_unidades,
               SUM(CASE WHEN estoque_atual <= estoque_minimo AND estoque_minimo > 0 THEN 1 ELSE 0 END) as alertas,
               SUM(CASE WHEN estoque_atual = 0 THEN 1 ELSE 0 END) as zerados
        FROM produtos WHERE ativo=1
    """).fetchone()
    conn.close()

    return render_template('estoque/index.html',
                           produtos=[dict(p) for p in produtos],
                           categorias=categorias,
                           resumo=dict(resumo),
                           categoria_sel=categoria, busca=busca, alerta=alerta)


@app.route('/estoque/movimentacoes')
@login_required
def estoque_movimentacoes():
    conn = get_db()
    produto_id = request.args.get('produto_id', '').strip()
    tipo       = request.args.get('tipo', '').strip()
    data_ini   = request.args.get('data_ini', '').strip()
    data_fim   = request.args.get('data_fim', '').strip()

    query  = """SELECT m.*, p.nome as produto_nome, p.categoria, pd.id as num_pedido
                FROM movimentacoes_estoque m
                JOIN produtos p ON p.id = m.produto_id
                LEFT JOIN pedidos pd ON pd.id = m.pedido_id
                WHERE 1=1"""
    params = []
    if produto_id:
        query += " AND m.produto_id = ?"; params.append(produto_id)
    if tipo:
        query += " AND m.tipo = ?"; params.append(tipo)
    if data_ini:
        query += " AND m.data >= ?"; params.append(data_ini)
    if data_fim:
        query += " AND m.data <= ?"; params.append(data_fim)
    query += " ORDER BY m.data DESC, m.id DESC LIMIT 500"

    movs     = conn.execute(query, params).fetchall()
    produtos = conn.execute(
        "SELECT id, nome, categoria FROM produtos WHERE ativo=1 ORDER BY nome"
    ).fetchall()
    conn.close()

    return render_template('estoque/movimentacoes.html',
                           movs=[dict(m) for m in movs], produtos=produtos,
                           produto_id=produto_id, tipo=tipo,
                           data_ini=data_ini, data_fim=data_fim)


@app.route('/estoque/saida', methods=['POST'])
@login_required
def estoque_saida():
    produto_id = request.form.get('produto_id')
    data = request.form.get('data') or datetime.now().strftime('%Y-%m-%d')
    obs  = request.form.get('observacoes', '').strip() or 'Venda'
    try:
        qtd = int(request.form.get('quantidade', ''))
        if qtd <= 0: raise ValueError
    except (ValueError, TypeError):
        flash('Quantidade inválida.', 'danger')
        return redirect(request.referrer or url_for('estoque'))

    conn = get_db()
    prod = conn.execute(
        "SELECT nome, estoque_atual FROM produtos WHERE id=?", (produto_id,)
    ).fetchone()
    if not prod:
        flash('Produto não encontrado.', 'danger')
        conn.close()
        return redirect(url_for('estoque'))
    if prod['estoque_atual'] < qtd:
        flash(f'Estoque insuficiente. Disponível: {prod["estoque_atual"]} un.', 'warning')
        conn.close()
        return redirect(url_for('estoque'))

    conn.execute(
        "INSERT INTO movimentacoes_estoque (produto_id,tipo,quantidade,data,observacoes) VALUES (?,?,?,?,?)",
        (produto_id, 'saida', qtd, data, obs)
    )
    conn.execute("UPDATE produtos SET estoque_atual = estoque_atual - ? WHERE id=?", (qtd, produto_id))
    conn.commit()
    conn.close()
    flash(f'Saída de {qtd} un. de "{prod["nome"]}" registrada.', 'success')
    return redirect(request.referrer or url_for('estoque'))


@app.route('/estoque/entrada_manual', methods=['POST'])
@login_required
def estoque_entrada_manual():
    produto_id = request.form.get('produto_id')
    tipo = request.form.get('tipo', 'entrada')
    data = request.form.get('data') or datetime.now().strftime('%Y-%m-%d')
    obs  = request.form.get('observacoes', '').strip() or ('Entrada manual' if tipo == 'entrada' else 'Ajuste')
    try:
        qtd = int(request.form.get('quantidade', ''))
        if qtd <= 0: raise ValueError
    except (ValueError, TypeError):
        flash('Quantidade inválida.', 'danger')
        return redirect(url_for('estoque'))

    if tipo not in ('entrada', 'ajuste'):
        tipo = 'entrada'

    conn = get_db()
    prod = conn.execute("SELECT nome FROM produtos WHERE id=?", (produto_id,)).fetchone()
    if not prod:
        flash('Produto não encontrado.', 'danger')
        conn.close()
        return redirect(url_for('estoque'))

    conn.execute(
        "INSERT INTO movimentacoes_estoque (produto_id,tipo,quantidade,data,observacoes) VALUES (?,?,?,?,?)",
        (produto_id, tipo, qtd, data, obs)
    )
    if tipo == 'entrada':
        conn.execute("UPDATE produtos SET estoque_atual = estoque_atual + ? WHERE id=?", (qtd, produto_id))
    else:
        conn.execute("UPDATE produtos SET estoque_atual = ? WHERE id=?", (qtd, produto_id))

    conn.commit()
    conn.close()
    flash(f'{"Ajuste" if tipo == "ajuste" else f"Entrada de {qtd} un."} de "{prod["nome"]}" registrada.', 'success')
    return redirect(url_for('estoque'))


@app.route('/estoque/minimo', methods=['POST'])
@login_required
def estoque_minimo():
    produto_id = request.form.get('produto_id')
    try:
        m = int(request.form.get('estoque_minimo', '0'))
        conn = get_db()
        conn.execute("UPDATE produtos SET estoque_minimo=? WHERE id=?", (m, produto_id))
        conn.commit()
        conn.close()
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'erro': str(e)}), 400


# ─────────────────────────────────────────────
# EXPORTAR EXCEL
# ─────────────────────────────────────────────

@app.route('/exportar/produtos')
@login_required
def exportar_produtos():
    conn = get_db()
    rows = conn.execute("""
        SELECT p.categoria, p.subcategoria, p.nome, p.tipo_modelo, p.descricao,
               p.quantidade, p.markup, p.estoque_atual, p.estoque_minimo,
               MIN(pr.preco_unitario) as melhor_preco,
               f.nome as melhor_fornecedor
        FROM produtos p
        LEFT JOIN precos pr ON pr.produto_id = p.id
        LEFT JOIN fornecedores f ON f.id = pr.fornecedor_id
            AND pr.preco_unitario = (
                SELECT MIN(pr2.preco_unitario) FROM precos pr2 WHERE pr2.produto_id = p.id
            )
        WHERE p.ativo = 1
        GROUP BY p.id, p.categoria, p.subcategoria, p.nome, p.tipo_modelo,
                 p.descricao, p.quantidade, p.markup, p.estoque_atual,
                 p.estoque_minimo, f.nome
        ORDER BY p.categoria, p.subcategoria, p.nome
    """).fetchall()

    # Busca todos os fornecedores de cada produto
    todos_precos = conn.execute("""
        SELECT pr.produto_id, f.nome as fornecedor, pr.preco_unitario
        FROM precos pr
        JOIN fornecedores f ON f.id = pr.fornecedor_id
        ORDER BY pr.produto_id, pr.preco_unitario
    """).fetchall()
    conn.close()

    # Agrupa fornecedores por produto
    precos_por_produto = {}
    for p in todos_precos:
        precos_por_produto.setdefault(p['produto_id'], []).append(
            f"{p['fornecedor']}: R$ {p['preco_unitario']:.2f}"
        )

    # Busca IDs dos produtos na mesma ordem
    conn = get_db()
    ids = conn.execute(
        "SELECT id, nome FROM produtos WHERE ativo=1 ORDER BY categoria, subcategoria, nome"
    ).fetchall()
    conn.close()
    id_list = [r['id'] for r in ids]

    # ── Monta o Excel ──────────────────────────────
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Produtos"

    # Cores da marca
    COR_VERDE   = "006851"
    COR_SAGE    = "8EA97F"
    COR_TERRA   = "B55426"
    COR_CREME   = "F5F1EE"
    COR_HEADER  = "FFFFFF"
    COR_ALT     = "F0F7F4"

    def cell_style(cell, bold=False, bg=None, color="212121",
                   align="left", wrap=False, border=False, size=10):
        cell.font = Font(name="DM Sans", bold=bold, color=color, size=size)
        if bg:
            cell.fill = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(
            horizontal=align, vertical="center", wrap_text=wrap
        )
        if border:
            thin = Side(style="thin", color="DDDDDD")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── Linha de título ────────────────────────────
    ws.merge_cells("A1:N1")
    ws["A1"] = "FLECHA VERDE — Relatório de Produtos"
    cell_style(ws["A1"], bold=True, bg=COR_VERDE, color=COR_HEADER,
               align="center", size=13)
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:N2")
    ws["A2"] = f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  {len(rows)} produto(s)"
    cell_style(ws["A2"], bg=COR_SAGE, color=COR_HEADER, align="center", size=9)
    ws.row_dimensions[2].height = 18

    ws.row_dimensions[3].height = 6  # espaçamento

    # ── Cabeçalhos ────────────────────────────────
    headers = [
        ("Categoria",        14), ("Subcategoria",    13),
        ("Produto",          28), ("Tipo / Modelo",   18),
        ("Qtd Compra",        9), ("Estoque Atual",    9),
        ("Melhor Fornecedor",18), ("Preço de Compra",  13),
        ("Markup",            9), ("Preço de Venda",   13),
        ("Margem R$",        12), ("Todos Fornecedores",32),
        ("Descrição",        30), ("Est. Mínimo",       9),
    ]

    for col, (label, width) in enumerate(headers, 1):
        c = ws.cell(row=4, column=col, value=label)
        cell_style(c, bold=True, bg=COR_VERDE, color=COR_HEADER,
                   align="center", border=True, size=9)
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.row_dimensions[4].height = 22
    ws.freeze_panes = "A5"

    # ── Dados ─────────────────────────────────────
    for i, (row, prod_id) in enumerate(zip(rows, id_list)):
        r = i + 5
        bg = COR_ALT if i % 2 == 0 else "FFFFFF"

        melhor = row['melhor_preco']
        markup = row['markup'] or 1.0
        preco_venda = round(melhor * (1 + markup), 2) if melhor else None
        margem = round(preco_venda - melhor, 2) if preco_venda and melhor else None
        markup_pct = f"{int(markup * 100)}%"
        todos_forn = "  |  ".join(precos_por_produto.get(prod_id, []))

        valores = [
            row['categoria'],
            row['subcategoria'] or "",
            row['nome'],
            row['tipo_modelo'] or "",
            row['quantidade'],
            row['estoque_atual'],
            row['melhor_fornecedor'] or "",
            melhor,
            markup_pct,
            preco_venda,
            margem,
            todos_forn,
            row['descricao'] or "",
            row['estoque_minimo'],
        ]

        for col, val in enumerate(valores, 1):
            c = ws.cell(row=r, column=col, value=val)
            is_money = col in (8, 10, 11)
            is_num   = col in (5, 6, 14)
            txt_color = COR_VERDE if col == 10 else ("888888" if col == 11 else "212121")

            cell_style(c, bg=bg, color=txt_color,
                       align="right" if (is_money or is_num) else "left",
                       wrap=(col in (3, 4, 12, 13)), border=True, size=9)

            if is_money and val is not None:
                c.number_format = 'R$ #,##0.00'
            if is_num and val is not None:
                c.number_format = '#,##0'

        ws.row_dimensions[r].height = 16

    # ── Aba de fornecedores ───────────────────────
    ws2 = wb.create_sheet("Fornecedores")

    ws2.merge_cells("A1:C1")
    ws2["A1"] = "FLECHA VERDE — Fornecedores"
    cell_style(ws2["A1"], bold=True, bg=COR_VERDE, color=COR_HEADER, align="center", size=12)
    ws2.row_dimensions[1].height = 28

    for col, (label, width) in enumerate([("Fornecedor", 24), ("Produtos", 8), ("Todos os Produtos", 60)], 1):
        c = ws2.cell(row=2, column=col, value=label)
        cell_style(c, bold=True, bg=COR_SAGE, color=COR_HEADER, align="center", border=True)
        ws2.column_dimensions[get_column_letter(col)].width = width

    conn = get_db()
    forn_data = conn.execute("""
        SELECT f.nome, COUNT(DISTINCT pr.produto_id) as total,
               GROUP_CONCAT(p.nome, ' | ') as produtos_lista
        FROM fornecedores f
        LEFT JOIN precos pr ON pr.fornecedor_id = f.id
        LEFT JOIN produtos p ON p.id = pr.produto_id AND p.ativo = 1
        GROUP BY f.id, f.nome
        ORDER BY f.nome
    """).fetchall()
    conn.close()

    for i, fd in enumerate(forn_data):
        r = i + 3
        bg = COR_ALT if i % 2 == 0 else "FFFFFF"
        for col, val in enumerate([fd['nome'], fd['total'], fd['produtos_lista'] or ""], 1):
            c = ws2.cell(row=r, column=col, value=val)
            cell_style(c, bg=bg, align="right" if col == 2 else "left",
                       wrap=(col == 3), border=True, size=9)
        ws2.row_dimensions[r].height = 15

    # ── Envia o arquivo ───────────────────────────
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    nome_arquivo = f"flecha-verde-produtos-{datetime.now().strftime('%Y%m%d-%H%M')}.xlsx"
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=nome_arquivo
    )


# ─────────────────────────────────────────────
# API
# ─────────────────────────────────────────────

@app.route('/api/subcategorias')
@login_required
def api_subcategorias():
    categoria = request.args.get('categoria', '')
    conn = get_db()
    rows = conn.execute(
        "SELECT DISTINCT subcategoria FROM produtos WHERE categoria=? AND subcategoria IS NOT NULL ORDER BY subcategoria",
        (categoria,)
    ).fetchall()
    conn.close()
    return jsonify([r['subcategoria'] for r in rows])


@app.route('/api/produto/<int:produto_id>/preco_fornecedor/<int:forn_id>')
@login_required
def api_preco_produto_forn(produto_id, forn_id):
    conn = get_db()
    row = conn.execute(
        "SELECT preco_unitario FROM precos WHERE produto_id=? AND fornecedor_id=?",
        (produto_id, forn_id)
    ).fetchone()
    if row:
        conn.close()
        return jsonify({'preco': row['preco_unitario']})
    row2 = conn.execute(
        "SELECT MIN(preco_unitario) as p FROM precos WHERE produto_id=?", (produto_id,)
    ).fetchone()
    conn.close()
    return jsonify({'preco': row2['p'] if row2 and row2['p'] else 0})


# ─────────────────────────────────────────────
# INIT
# ─────────────────────────────────────────────

if __name__ == '__main__':
    init_db()
    print("Sistema Flecha Verde em http://localhost:5000")
    app.run(debug=True, port=5000)
