# proyecto1
primer invento
class Persona {
  int? id;
  String nombre;
  String numeroControl;
  String fechaNacimiento;
  String curp;
  String foto;
  String observaciones;

  Persona({
    this.id,
    required this.nombre,
    required this.numeroControl,
    required this.fechaNacimiento,
    required this.curp,
    required this.foto,
    required this.observaciones
  });

  Map<String, dynamic> toMap() {
    return {
      'id': id,
      'nombre': nombre,
      'numero_control': numeroControl,
      'fecha_nacimiento': fechaNacimiento,
      'curp': curp,
      'foto': foto,
      'observaciones': observaciones
    };
  }
}
final database = openDatabase(
  'personas.db',
  version: 1,
  onCreate: (db, version) {
    return db.execute(
      "CREATE TABLE personas(id INTEGER PRIMARY KEY, nombre TEXT, numero_control TEXT, fecha_nacimiento TEXT, curp TEXT, foto TEXT, observaciones TEXT)"
    );
  },
);
Future<void> insertarPersona(Persona persona) async {
  final db = await database;
  await db.insert(
    'personas',
    persona.toMap(),
    conflictAlgorithm: ConflictAlgorithm.replace,
  );
}
var excel = Excel.createExcel();
Sheet sheetObject = excel['Datos'];

sheetObject.appendRow([
  persona.nombre,
  persona.numeroControl,
  persona.fechaNacimiento,
  persona.curp
]);
final pdf = pw.Document();

pdf.addPage(
 pw.Page(
  build: (pw.Context context) {
    return pw.Text("Registro de personas");
  }
 )
);
app-release.apk
flutter build apk
