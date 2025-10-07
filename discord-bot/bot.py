# bot.py
import os
import random
from dotenv import load_dotenv
load_dotenv()
TOKEN = os.getenv("DISCORD_TOKEN")

import discord
from discord import app_commands
from discord.ext import commands
import openpyxl
from flask import Flask
from threading import Thread

# =========================
# Keep-alive Webserver (für Replit/Railway)
# =========================
def keep_alive():
    app = Flask("")

    @app.route("/")
    def home():
        return "Bot ist online"

    def run():
        app.run(host="0.0.0.0", port=8080)

    t = Thread(target=run)
    t.start()

keep_alive()

# =========================
# Bot Setup
# =========================
intents = discord.Intents.default()
intents.members = True
intents.message_content = True
bot = commands.Bot(command_prefix="!", intents=intents)

# =========================
# Konfiguration
# =========================
GUILD_ID = 1415383970337652739
registration_channel_name = "🛜│registration"
applications_channel_name = "bewerbungen"
ticket_logs_channel_name = "ticket-logs"
support_roles = ["🛡️ Admin", "🦸 Owner"]
participant_role_name = "✅ Teilnehmer"
owner_role_name = "🦸 Owner"

excel_file = "registrations.xlsx"
registration_open = True
pending_registrations = {}  # user_id: answers
custom_nametags = {}

# =========================
# Excel Initialisierung
# =========================
if not os.path.exists(excel_file):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bewerbungen"
    ws.append(["User", "Frage 1", "Frage 2", "Frage 3", "Status"])
    wb.save(excel_file)

def excel_append_application(username: str, answers: list[str]):
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    ws.append([username, answers[0], answers[1], answers[2], "Offen"])
    wb.save(excel_file)

def excel_update_status(username: str, status: str):
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if row[0].value == username:
            row[4].value = status
            break
    wb.save(excel_file)

# =========================
# Ticket-System
# =========================
class TicketActionView(discord.ui.View):
    def __init__(self, owner_id):
        super().__init__(timeout=None)
        self.owner_id = owner_id
        self.taken_by = None

    @discord.ui.button(label="🟢 Übernehmen", style=discord.ButtonStyle.blurple, custom_id="ticket_take_v1")
    async def take_ticket(self, interaction: discord.Interaction, button: discord.ui.Button):
        if not any(role.name in support_roles for role in interaction.user.roles):
            return await interaction.response.send_message("❌ Du darfst das Ticket nicht übernehmen.", ephemeral=True)
        self.taken_by = interaction.user.id
        await interaction.response.send_message(f"✅ Ticket übernommen von {interaction.user.mention}", ephemeral=True)

    @discord.ui.button(label="🔒 Ticket schließen", style=discord.ButtonStyle.red, custom_id="ticket_close_v1")
    async def close_ticket(self, interaction: discord.Interaction, button: discord.ui.Button):
        if self.taken_by != interaction.user.id:
            return await interaction.response.send_message("❌ Nur der Admin, der das Ticket übernommen hat, darf schließen.", ephemeral=True)

        messages = [f"{m.author}: {m.content}" async for m in interaction.channel.history(limit=None, oldest_first=True)]
        content = "\n".join(messages)
        filename = f"ticket-{interaction.channel.name}.txt"
        with open(filename, "w", encoding="utf-8") as f:
            f.write(content)

        logs_channel = discord.utils.get(interaction.guild.text_channels, name=ticket_logs_channel_name)
        if logs_channel:
            await logs_channel.send(content=f"📁 Log von {interaction.channel.name}", file=discord.File(filename))
        else:
            await interaction.channel.send(file=discord.File(filename))

        try:
            os.remove(filename)
        except Exception:
            pass

        await interaction.channel.delete()

class TicketCreateView(discord.ui.View):
    def __init__(self):
        super().__init__(timeout=None)

    @discord.ui.button(label="🎟️ Ticket erstellen", style=discord.ButtonStyle.green, custom_id="create_ticket_v1")
    async def create_ticket(self, interaction: discord.Interaction, button: discord.ui.Button):
        guild = interaction.guild
        overwrites = {
            guild.default_role: discord.PermissionOverwrite(read_messages=False),
            interaction.user: discord.PermissionOverwrite(read_messages=True)
        }
        for role_name in support_roles:
            role = discord.utils.get(guild.roles, name=role_name)
            if role:
                overwrites[role] = discord.PermissionOverwrite(read_messages=True)

        channel = await guild.create_text_channel(name=f"ticket-{interaction.user.name}", overwrites=overwrites)

        embed = discord.Embed(
            title=f"🎫 Ticket von {interaction.user.name}",
            description="Support wird dir bald helfen.\nBenutze die Buttons unten:",
            color=discord.Color.orange()
        )
        view = TicketActionView(interaction.user.id)
        await channel.send(embed=embed, view=view)
        await interaction.response.send_message(f"✅ Ticket erstellt: {channel.mention}", ephemeral=True)

        bot.add_view(view)

# =========================
# Registrierungssystem + Bewerbungen
# =========================
registration_open = True
pending_registrations = {}  # user_id: answers
applications_channel_name = "bewerbungen"
owner_role_name = "🦸 Owner"
participant_role_name = "✅ Teilnehmer"

class RegistrationView(discord.ui.View):
    def __init__(self):
        super().__init__(timeout=None)

    @discord.ui.button(label="🎟️ Jetzt registrieren", style=discord.ButtonStyle.green, custom_id="register_button")
    async def register(self, interaction: discord.Interaction, button: discord.ui.Button):
        global registration_open
        if not registration_open:
            return await interaction.response.send_message("❌ Die Registrierung ist geschlossen.", ephemeral=True)

        await interaction.response.send_message("✅ Ich schicke dir eine DM zur Registrierung.", ephemeral=True)
        
        try:
            dm = await interaction.user.create_dm()
            questions = [
                "Wie alt bist du?",
                "Wie lange spielst du schon Minecraft?",
                "Hast du das Modpack bereits?"
            ]
            answers = []
            for q in questions:
                await dm.send(q)
                msg = await bot.wait_for(
                    "message",
                    check=lambda m: m.author == interaction.user and isinstance(m.channel, discord.DMChannel)
                )
                answers.append(msg.content)
            
            pending_registrations[interaction.user.id] = answers
            excel_append_application(interaction.user.name, answers)

            # Bewerbung in Channel posten
            app_channel = discord.utils.get(interaction.guild.text_channels, name=applications_channel_name)
            if app_channel:
                embed = discord.Embed(
                    title=f"📝 Bewerbung von {interaction.user.name}",
                    description="\n".join([f"**Frage {i+1}:** {a}" for i, a in enumerate(answers)]),
                    color=discord.Color.blue()
                )
                view = ApplicationActionView(interaction.user.id)
                await app_channel.send(embed=embed, view=view)

        except discord.Forbidden:
            await interaction.followup.send("❌ Ich konnte dir keine DM senden.", ephemeral=True)


class ApplicationActionView(discord.ui.View):
    def __init__(self, applicant_id):
        super().__init__(timeout=None)
        self.applicant_id = applicant_id

    async def check_owner(self, interaction: discord.Interaction):
        if owner_role_name not in [role.name for role in interaction.user.roles]:
            await interaction.response.send_message("❌ Nur Owner dürfen Bewerbungen bearbeiten.", ephemeral=True)
            return False
        return True

    @discord.ui.button(label="✅ Annehmen", style=discord.ButtonStyle.green, custom_id="accept_app")
    async def accept(self, interaction: discord.Interaction, button: discord.ui.Button):
        if not await self.check_owner(interaction):
            return
        member = interaction.guild.get_member(self.applicant_id)
        role = discord.utils.get(interaction.guild.roles, name=participant_role_name)
        if member and role:
            await member.add_roles(role)
            await interaction.response.send_message(f"✅ {member.mention} wurde akzeptiert.", ephemeral=True)
        button.disabled = True

    @discord.ui.button(label="❌ Ablehnen", style=discord.ButtonStyle.red, custom_id="reject_app")
    async def reject(self, interaction: discord.Interaction, button: discord.ui.Button):
        if not await self.check_owner(interaction):
            return
        member = interaction.guild.get_member(self.applicant_id)
        if member:
            await interaction.response.send_message(f"❌ Bewerbung von {member.mention} wurde abgelehnt.", ephemeral=True)
        button.disabled = True

    @discord.ui.button(label="↩️ Rückgängig", style=discord.ButtonStyle.gray, custom_id="undo_app")
    async def undo(self, interaction: discord.Interaction, button: discord.ui.Button):
        if not await self.check_owner(interaction):
            return
        member = interaction.guild.get_member(self.applicant_id)
        role = discord.utils.get(interaction.guild.roles, name=participant_role_name)
        if member and role in member.roles:
            await member.remove_roles(role)
            await interaction.response.send_message(f"↩️ Die Bewerbung von {member.mention} wurde rückgängig gemacht.", ephemeral=True)
        button.disabled = True

# =========================
# Hilfsfunktionen
# =========================
async def clear_old_registration_messages(guild: discord.Guild):
    reg_channel = discord.utils.get(guild.text_channels, name=registration_channel_name)
    if not reg_channel:
        return
    async for msg in reg_channel.history(limit=50):
        if msg.author == bot.user:
            try:
                await msg.delete()
            except:
                pass

async def update_registration_embed_for_guild(guild: discord.Guild):
    reg_channel = discord.utils.get(guild.text_channels, name=registration_channel_name)
    if not reg_channel:
        return
    await clear_old_registration_messages(guild)
    desc = "Klicke auf den Button, um dich zu registrieren." if registration_open else "❌ **Registrierungen sind geschlossen.**"
    embed = discord.Embed(title="📝 Registrierung", description=desc, color=discord.Color.blue())
    embed.set_footer(text="Komm ins Projekt!")
    await reg_channel.send(embed=embed, view=RegistrationView())

# =========================
# Slash-Commands
# =========================
@bot.tree.command(name="registration_open", description="Öffnet die Registrierung")
async def registration_open_cmd(interaction: discord.Interaction):
    global registration_open
    if not any(role.name in support_roles for role in interaction.user.roles):
        return await interaction.response.send_message("❌ Keine Berechtigung.", ephemeral=True)
    registration_open = True
    await update_registration_embed_for_guild(interaction.guild)
    await interaction.response.send_message("✅ Registrierung geöffnet.", ephemeral=True)

@bot.tree.command(name="registration_close", description="Schließt die Registrierung")
async def registration_close_cmd(interaction: discord.Interaction):
    global registration_open
    if not any(role.name in support_roles for role in interaction.user.roles):
        return await interaction.response.send_message("❌ Keine Berechtigung.", ephemeral=True)
    registration_open = False
    await update_registration_embed_for_guild(interaction.guild)
    await interaction.response.send_message("❌ Registrierung geschlossen.", ephemeral=True)

@bot.tree.command(name="clear", description="Löscht Nachrichten")
@app_commands.describe(amount="Anzahl der Nachrichten")
async def clear(interaction: discord.Interaction, amount: int):
    if not interaction.user.guild_permissions.manage_messages:
        return await interaction.response.send_message("❌ Keine Berechtigung.", ephemeral=True)
    if isinstance(interaction.channel, discord.TextChannel):
        deleted = await interaction.channel.purge(limit=amount)
        await interaction.response.send_message(f"✅ {len(deleted)} Nachrichten gelöscht.", ephemeral=True)
    else:
        await interaction.response.send_message("❌ Dieser Befehl funktioniert hier nicht.", ephemeral=True)

@bot.tree.command(name="kick", description="Kicke einen User")
@app_commands.describe(member="User", reason="Grund")
async def kick(interaction: discord.Interaction, member: discord.Member, reason: str = "Kein Grund angegeben"):
    if not interaction.user.guild_permissions.kick_members:
        return await interaction.response.send_message("❌ Keine Berechtigung.", ephemeral=True)
    await member.kick(reason=reason)
    await interaction.response.send_message(f"✅ {member} wurde gekickt.", ephemeral=True)

@bot.tree.command(name="ban", description="Banne einen User")
@app_commands.describe(member="User", reason="Grund")
async def ban(interaction: discord.Interaction, member: discord.Member, reason: str = "Kein Grund angegeben"):
    if not interaction.user.guild_permissions.ban_members:
        return await interaction.response.send_message("❌ Keine Berechtigung.", ephemeral=True)
    await member.ban(reason=reason)
    await interaction.response.send_message(f"🔨 {member} wurde gebannt.", ephemeral=True)

@bot.tree.command(name="minigame", description="Rate eine Zahl zwischen 1 und 10")
@app_commands.describe(zahl="Dein Tipp")
async def minigame(interaction: discord.Interaction, zahl: int):
    geheim = random.randint(1, 10)
    if zahl == geheim:
        await interaction.response.send_message(f"🎉 Richtig geraten! Die Zahl war {geheim}.")
    else:
        await interaction.response.send_message(f"❌ Falsch! Meine Zahl war {geheim}.")

@bot.tree.command(name="nametag", description="Zeigt den Nametag eines Users an")
@app_commands.describe(user="Optional: User auswählen")
async def nametag(interaction: discord.Interaction, user: discord.Member = None):
    user = user or interaction.user
    if user.id in custom_nametags:
        await interaction.response.send_message(f"Nametag von {user.display_name}: **{custom_nametags[user.id]}**", ephemeral=True)
    else:
        await interaction.response.send_message(f"Nametag von {user.display_name}: **{user.display_name}**", ephemeral=True)

@bot.tree.command(name="nametag_set", description="Setzt einen Nametag für einen User")
@app_commands.describe(user="User auswählen", name="Neuer Nametag")
async def nametag_set(interaction: discord.Interaction, user: discord.Member, name: str):
    if not interaction.user.guild_permissions.administrator:
        return await interaction.response.send_message("❌ Nur Admins dürfen Nametags setzen.", ephemeral=True)
    custom_nametags[user.id] = name
    await interaction.response.send_message(f"✅ Nametag für {user.display_name} gesetzt auf **{name}**", ephemeral=True)

# =========================
# On Ready
# =========================
@bot.event
async def on_ready():
    print(f"✅ Bot ist online als {bot.user}")
    guild_obj = discord.Object(id=GUILD_ID)
    await bot.tree.sync(guild=guild_obj)

    for g in bot.guilds:
        # Alte Registrierungsnachrichten löschen & neues Embed posten
        await update_registration_embed_for_guild(g)

        # Persistente Views registrieren (nur die, die immer verfügbar sein sollen)
        bot.add_view(RegistrationView())
        bot.add_view(TicketCreateView())

    # ApplicationActionView wird **nur beim Erstellen einer Bewerbung** registriert
    # Sie muss nicht hier im on_ready als "dummy" existieren

# =========================
# Start Bot
# =========================
bot.run(TOKEN)
