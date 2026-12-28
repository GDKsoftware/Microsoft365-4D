unit MSGraph.Graph.Contacts.Tests;

interface

uses
  DUnitX.TestFramework,
  MSGraph.Graph.Http,
  MSGraph.Graph.Http.Transport.Fake,
  MSGraph.Graph.Contacts.Interfaces;

type
  [TestFixture]
  TContactsClientTests = class
  strict private
    FFake: IFakeGraphHttpTransport;
    FGraphClient: TGraphHttpClient;
    FContactsClient: IContactsClient;

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure GetContact_PlainId_RequestsThatContact;
    [Test]
    procedure GetContact_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    procedure UpdateContact_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    procedure DeleteContact_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    procedure DeleteContact_DotId_RaisesWithoutRequest(const ContactId: string);
    [Test]
    procedure GetContact_EmptyId_RaisesWithoutRequest;
  end;

implementation

uses
  MSGraph.Graph.Path,
  MSGraph.Graph.Contacts;

const
  DummyAccessToken = 'unit-test-token';
  ContactsUrl = 'https://graph.microsoft.com/v1.0/me/contacts';
  PlainContactId = 'AAMkContact-_x';
  ContactIdWithSlash = 'AAA/BBB';
  ContactUrlWithEncodedSlash = ContactsUrl + '/AAA%2FBBB';
  ContactResponse = '{"id":"AAMkContact-_x","displayName":"Jane Doe"}';
  NoContent = '';
  NoContactId = '';
  GivenName = 'Jane';
  Surname = 'Doe';
  NoValue = '';
  NoRequests = 0;
  PatchMethod = 'PATCH';
  DeleteMethod = 'DELETE';

{ TContactsClientTests }

procedure TContactsClientTests.Setup;
begin
  FFake           := TFakeGraphHttpTransport.Create;
  FGraphClient    := TGraphHttpClient.Create(DummyAccessToken, FFake);
  FContactsClient := TContactsClient.Create(FGraphClient, True);
end;

procedure TContactsClientTests.TearDown;
begin
  FContactsClient := nil;
  FGraphClient := nil;
  FFake := nil;
end;

procedure TContactsClientTests.GetContact_PlainId_RequestsThatContact;
begin
  FFake.EnqueueResponse(200, ContactResponse);

  const Contact = FContactsClient.GetContact(PlainContactId);

  Assert.StartsWith(ContactsUrl + '/' + PlainContactId + '?', FFake.LastRequest.Url);
  Assert.AreEqual(PlainContactId, Contact.Id);
end;

procedure TContactsClientTests.GetContact_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, ContactResponse);

  FContactsClient.GetContact(ContactIdWithSlash);

  Assert.StartsWith(ContactUrlWithEncodedSlash + '?', FFake.LastRequest.Url);
end;

procedure TContactsClientTests.UpdateContact_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, ContactResponse);

  FContactsClient.UpdateContact(ContactIdWithSlash, GivenName, Surname, NoValue, NoValue, NoValue, NoValue);

  Assert.AreEqual(PatchMethod, FFake.LastRequest.Method);
  Assert.AreEqual(ContactUrlWithEncodedSlash, FFake.LastRequest.Url);
end;

procedure TContactsClientTests.DeleteContact_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(204, NoContent);

  const Deleted = FContactsClient.DeleteContact(ContactIdWithSlash);

  Assert.IsTrue(Deleted);
  Assert.AreEqual(DeleteMethod, FFake.LastRequest.Method);
  Assert.AreEqual(ContactUrlWithEncodedSlash, FFake.LastRequest.Url);
end;

procedure TContactsClientTests.DeleteContact_DotId_RaisesWithoutRequest(const ContactId: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FContactsClient.DeleteContact(ContactId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TContactsClientTests.GetContact_EmptyId_RaisesWithoutRequest;
begin
  Assert.WillRaise(
    procedure
    begin
      FContactsClient.GetContact(NoContactId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

end.
